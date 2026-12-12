using FluentDocx.Model;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;

namespace FluentDocx.Operations;

/// <summary>
/// Reconstructs an in-memory <see cref="WordDocument"/> from a PDF (v7 §G.1).
/// PdfPig reads the per-glyph geometry; this class turns it into the model the
/// serializers already consume. It is a reconstruction from text positions, not
/// a faithful round-trip — what it cannot state is documented on
/// <see cref="WordDocument.LoadPdf"/> and in the plan's §6 and §9.
/// </summary>
/// <remarks>
/// <para>
/// Internal by the <c>HtmlConverter</c>/<c>MarkdownConverter</c> precedent: the public
/// surface is <c>WordDocument.LoadPdf</c>, and no PdfPig type appears in any signature
/// (the boundary test asserts it).
/// </para>
/// <para>
/// The reconstruction constants are the §9 calibration probe's measurements, not guesses:
/// <see cref="Letter.PointSize"/> is the size in points 1:1; letters of one line share an
/// exact baseline Y; a size change is the only paragraph boundary a default document
/// evidences; font names carry a six-letter subset tag to strip.
/// </para>
/// </remarks>
internal static class PdfToDocxConverter
{
    /// <summary>
    /// The baseline-Y band within which letters count as one line. The §9 probe measured
    /// letters of one line sharing an exact Y (jitter ≤ 0.02 pt) and distinct lines a
    /// pitch (≥ 12 pt) apart; 0.5 pt sits between the two with room.
    /// </summary>
    private const double BaselineTolerancePt = 0.5;

    /// <summary>Reconstructs a document from a PDF stream.</summary>
    public static WordDocument Convert(Stream source)
    {
        ArgumentNullException.ThrowIfNull(source);

        var doc = new WordDocument();
        using var pdf = PdfDocument.Open(source, new ParsingOptions { UseLenientParsing = true });

        if (pdf.NumberOfPages == 0)
            return doc;

        // Page geometry from the first page (plan §4.6): size and orientation are
        // observable; margins are not, so the document keeps its defaults.
        var first = pdf.GetPage(1);
        doc.Model.PageWidthPt = first.Width;
        doc.Model.PageHeightPt = first.Height;
        doc.Model.PageOrientation = first.Width > first.Height
            ? WordPageOrientation.Landscape
            : WordPageOrientation.Portrait;

        foreach (var page in pdf.GetPages())
        {
            foreach (var runs in GroupIntoParagraphs(page))
            {
                var paragraph = new WordParagraph();
                foreach (var run in runs)
                    paragraph.AddRun(run);
                doc.Model.Add(paragraph);
            }
        }

        return doc;
    }

    /// <summary>
    /// Groups a page's letters into paragraphs: lines top to bottom, a new paragraph at
    /// every effective-size change (§9.4 — the only boundary the probe could evidence).
    /// </summary>
    private static List<List<WordRun>> GroupIntoParagraphs(Page page)
    {
        var paragraphs = new List<List<WordRun>>();
        List<WordRun>? current = null;
        double? paragraphSize = null;

        foreach (var line in GroupIntoLines(page))
        {
            var runs = RunsOfLine(line);
            if (runs.Count == 0)
                continue;

            var size = line[0].PointSize;
            if (current is null || !Nullable.Equals(size, paragraphSize))
            {
                current = new List<WordRun>();
                paragraphs.Add(current);
                paragraphSize = size;
            }

            // A wrapped line loses the space at its break (the probe: lines end at the
            // last glyph of a word), so the separator is restored unless one side of
            // the join already carries it.
            if (current.Count > 0 &&
                !current[^1].Text.EndsWith(' ') && !runs[0].Text.StartsWith(' '))
            {
                runs[0] = new WordRun(" " + runs[0].Text)
                {
                    FontSize = runs[0].FontSize,
                    FontName = runs[0].FontName,
                };
            }

            current.AddRange(runs);
        }

        return paragraphs;
    }

    /// <summary>
    /// Groups a page's letters into lines, top to bottom. Rotated text is not
    /// reconstructed (plan §4.2): only horizontal letters carry a reading-order
    /// baseline. The sort is by (Y descending, X ascending) rather than trusting
    /// content order — the probe saw the two coincide, but PDFs draw text in any order.
    /// </summary>
    private static List<List<Letter>> GroupIntoLines(Page page)
    {
        var letters = page.Letters
            .Where(letter => letter.TextOrientation == TextOrientation.Horizontal)
            .OrderByDescending(letter => letter.Location.Y)
            .ThenBy(letter => letter.Location.X)
            .ToList();

        var lines = new List<List<Letter>>();
        foreach (var letter in letters)
        {
            if (lines.Count > 0 &&
                Math.Abs(letter.Location.Y - lines[^1][0].Location.Y) <= BaselineTolerancePt)
            {
                lines[^1].Add(letter);
            }
            else
            {
                lines.Add([letter]);
            }
        }

        return lines;
    }

    /// <summary>
    /// Splits one line into runs wherever the size or the subset-stripped family changes;
    /// each run carries its text, point size and family (§4.4).
    /// </summary>
    private static List<WordRun> RunsOfLine(List<Letter> line)
    {
        var runs = new List<WordRun>();
        double? runSize = null;
        string? runFont = null;

        foreach (var letter in line)
        {
            var size = letter.PointSize;
            var font = StripSubsetPrefix(letter.FontName);

            if (runs.Count > 0 &&
                Nullable.Equals(size, runSize) &&
                string.Equals(font, runFont, StringComparison.Ordinal))
            {
                runs[^1].Text += letter.Value;
            }
            else
            {
                runs.Add(new WordRun(letter.Value) { FontSize = size, FontName = font });
                runSize = size;
                runFont = font;
            }
        }

        return runs;
    }

    /// <summary>
    /// PDFs name subset faces with a six-letter tag and a plus ("AAAAAA+Carlito", §9.5);
    /// the model carries the family, so the tag is stripped — only at the tag's exact
    /// position, so a family name that happens to contain a plus elsewhere survives.
    /// </summary>
    private static string StripSubsetPrefix(string? fontName)
    {
        if (string.IsNullOrEmpty(fontName))
            return string.Empty;

        return fontName.Length > 7 && fontName[6] == '+'
            ? fontName[7..]
            : fontName;
    }
}