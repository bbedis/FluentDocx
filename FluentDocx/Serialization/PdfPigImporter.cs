using FluentDocx.Model;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;

namespace FluentDocx.Serialization;

/// <summary>
/// The PdfPig implementation of <see cref="IPdfImporter"/> (v7 §G.1): PdfPig reads the
/// per-glyph geometry and this class turns it into the model the serializers already
/// consume. It is a reconstruction from text positions, not a faithful round-trip — what
/// it cannot state is documented on <see cref="WordDocument.LoadPdf"/> and in the plan's
/// §6 and §9.
/// </summary>
/// <remarks>
/// <para>
/// Internal by design: the public surface is <see cref="IPdfImporter"/> plus
/// <c>WordDocument.LoadPdf</c>, reached through the <see cref="EngineOptions.PdfImporter"/>
/// seam, and no PdfPig type appears in any signature (the boundary test asserts it). The
/// seam exists so the engine can be substituted — another library, or a reader this project
/// ships later — without the call site changing.
/// </para>
/// <para>
/// The reconstruction constants are the §9 calibration probe's measurements, not guesses:
/// <see cref="Letter.PointSize"/> is the size in points 1:1; letters of one line share an
/// exact baseline Y; a size change is the only paragraph boundary a default document
/// evidences; font names carry a six-letter subset tag to strip.
/// </para>
/// </remarks>
internal sealed class PdfPigImporter : IPdfImporter
{
    /// <summary>
    /// The baseline-Y band within which letters count as one line. The §9 probe measured
    /// letters of one line sharing an exact Y (jitter ≤ 0.02 pt) and distinct lines a
    /// pitch (≥ 12 pt) apart; 0.5 pt sits between the two with room.
    /// </summary>
    private const double BaselineTolerancePt = 0.5;

    /// <inheritdoc />
    public void Import(WordDocument target, Stream source)
    {
        ArgumentNullException.ThrowIfNull(target);
        ArgumentNullException.ThrowIfNull(source);

        using var pdf = PdfDocument.Open(source, new ParsingOptions { UseLenientParsing = true });

        if (pdf.NumberOfPages == 0)
            return;

        // Page geometry from the first page (plan §4.6): size and orientation are
        // observable; margins are not, so the document keeps its defaults.
        var first = pdf.GetPage(1);
        target.Model.PageWidthPt = first.Width;
        target.Model.PageHeightPt = first.Height;
        target.Model.PageOrientation = first.Width > first.Height
            ? WordPageOrientation.Landscape
            : WordPageOrientation.Portrait;

        foreach (var page in pdf.GetPages())
        {
            foreach (var element in ReconstructPage(page))
                target.Model.Add(element);
        }
    }

    /// <summary>
    /// Reconstructs one page into flow order: paragraphs and images interleaved by
    /// their vertical position, top of page first. An image's <c>BoundingBox.Top</c> is the
    /// visual top — the §9 probe's glyph boxes put Top above the baseline — and a
    /// paragraph stands at its first line's baseline, so the two sort into one flow.
    /// </summary>
    private static List<WordElement> ReconstructPage(Page page)
    {
        var items = new List<(double TopPt, WordElement Element)>();

        foreach (var (runs, topPt) in GroupIntoParagraphs(page, LinkMapOf(page)))
        {
            var paragraph = new WordParagraph();
            foreach (var run in runs)
                paragraph.AddRun(run);
            items.Add((topPt, paragraph));
        }

        foreach (var image in page.GetImages())
        {
            var wordImage = ImageOf(image);
            if (wordImage is not null)
                items.Add((image.BoundingBox.Top, wordImage));
        }

        return [.. items.OrderByDescending(item => item.TopPt).Select(item => item.Element)];
    }

    /// <summary>
    /// Maps each letter of the page to the URI of the link annotation covering it
    /// (v7 §G.1, hyperlinks slice). PdfPig resolves <c>Hyperlink.Letters</c> to the
    /// page's own letter instances (§9 probe, 2026-12-13), so the map is keyed by
    /// reference — a letter two links cover keeps the first (an overlapping link
    /// pair is pathological; recorded, not papered over). A link stating no URI
    /// (an internal destination) is skipped: the model carries a URL or nothing.
    /// </summary>
    private static Dictionary<Letter, string> LinkMapOf(Page page)
    {
        var map = new Dictionary<Letter, string>(ReferenceEqualityComparer.Instance);
        foreach (var link in page.GetHyperlinks())
        {
            if (link.Uri is not string uri)
                continue;
            foreach (var letter in link.Letters)
                map.TryAdd(letter, uri);
        }
        return map;
    }

    /// <summary>
    /// Reads one PDF image into the model. PDF-bitmap images decode to PNG; a
    /// directly-embedded JPEG is already a valid JPEG file (the wiki: <c>TryGetBytes</c>
    /// returns false for it, <c>RawBytes</c> is the file), so the magic bytes decide
    /// the format, not an extension. An image neither door yields is skipped —
    /// recorded, not papered over.
    /// </summary>
    private static WordImage? ImageOf(IPdfImage image)
    {
        byte[] data;
        string format;

        if (image.TryGetPng(out var png))
        {
            data = png.ToArray();
            format = "png";
        }
        else if (image.RawBytes is { Length: > 2 } raw && raw[0] == 0xFF && raw[1] == 0xD8)
        {
            // RawBytes is a Span in 0.1.16 (the wiki's snippet says byte[]) — copy it.
            data = raw.ToArray();
            format = "jpeg";
        }
        else
        {
            return null;
        }

        var bounds = image.BoundingBox;
        return new WordImage(data, format, bounds.Width, bounds.Height);
    }

    /// <summary>
    /// Groups a page's letters into paragraphs: lines top to bottom, a new paragraph at
    /// every effective-size change (§9.4 — the only boundary the probe could evidence).
    /// Each paragraph stands at its first line's baseline Y — the flow position the
    /// page's images are interleaved against.
    /// </summary>
    private static List<(List<WordRun> Runs, double TopPt)> GroupIntoParagraphs(Page page, Dictionary<Letter, string> links)
    {
        var paragraphs = new List<(List<WordRun> Runs, double TopPt)>();
        List<WordRun>? current = null;
        double? paragraphSize = null;

        foreach (var line in GroupIntoLines(page))
        {
            var runs = RunsOfLine(line, links);
            if (runs.Count == 0)
                continue;

            var size = line[0].PointSize;
            if (current is null || !Nullable.Equals(size, paragraphSize))
            {
                current = new List<WordRun>();
                paragraphs.Add((current, line[0].Location.Y));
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
                    Bold = runs[0].Bold,
                    Italic = runs[0].Italic,
                    HyperlinkUrl = runs[0].HyperlinkUrl,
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
    /// Splits one line into runs wherever the size, the subset-stripped family, the
    /// bold/italic state or the covering link changes; each run carries its text, point
    /// size, family, the bold/italic flags read from <c>FontDetails</c> (§4.4, §9.6) and
    /// the URI of the link annotation covering it, if any (the hyperlinks slice). The
    /// family name is kept as the PDF names it — a style suffix may remain — and the
    /// flags are the authoritative style; underline is not a font flag and is not read here.
    /// </summary>
    private static List<WordRun> RunsOfLine(List<Letter> line, Dictionary<Letter, string> links)
    {
        var runs = new List<WordRun>();
        double? runSize = null;
        string? runFont = null;
        bool runBold = false;
        bool runItalic = false;
        string? runLink = null;

        foreach (var letter in line)
        {
            var size = letter.PointSize;
            var font = StripSubsetPrefix(letter.FontName);
            var details = letter.FontDetails;
            var bold = details?.IsBold ?? false;
            var italic = details?.IsItalic ?? false;
            var link = links.TryGetValue(letter, out var uri) ? uri : null;

            if (runs.Count > 0 &&
                Nullable.Equals(size, runSize) &&
                string.Equals(font, runFont, StringComparison.Ordinal) &&
                bold == runBold &&
                italic == runItalic &&
                link == runLink)
            {
                runs[^1].Text += letter.Value;
            }
            else
            {
                var run = new WordRun(letter.Value) { FontSize = size, FontName = font };
                if (bold)
                    run.Bold = true;
                if (italic)
                    run.Italic = true;
                if (link is not null)
                    run.HyperlinkUrl = link;
                runs.Add(run);
                runSize = size;
                runFont = font;
                runBold = bold;
                runItalic = italic;
                runLink = link;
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