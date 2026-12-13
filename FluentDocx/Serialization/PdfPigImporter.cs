using System.Text.RegularExpressions;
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

    /// <summary>
    /// The bullet glyphs the reconstruction recognises as list markers (v7 §G.1, lists
    /// slice). The exporter writes "•" and "▪"; the set covers the bullet characters a
    /// real PDF commonly carries. A marker outside the set — a private-use Dingbats
    /// code, for instance — is not detected: recorded, not papered over.
    /// </summary>
    private static readonly char[] BulletGlyphs = ['•', '▪', '·', '●', '○'];

    /// <summary>
    /// A numbered marker: one to three digits, a period or parenthesis, and no digit
    /// after it (so "3.14 is pi" stays a paragraph), plus any spaces the marker
    /// carries before the text. A PDF's tab to the indent is positioning, not a glyph,
    /// so the space class is belt-and-braces.
    /// </summary>
    private static readonly Regex NumberMarker = new(@"^\d{1,3}[.)](?!\d)[ \t]*");

    /// <inheritdoc />
    public void Import(WordDocument target, Stream source)
    {
        ArgumentNullException.ThrowIfNull(target);
        ArgumentNullException.ThrowIfNull(source);

        using var pdf = PdfDocument.Open(source, new ParsingOptions { UseLenientParsing = true });

        if (pdf.NumberOfPages == 0)
            return;

        // Page geometry is observable per page (plan §4.6); margins are not, so the
        // document keeps its defaults. A page whose size differs from the group
        // before it ends that group with a section break carrying the ended
        // geometry (the per-page sections slice — the way Word states a setup that
        // changes mid-document); the document-global statement — the last section's
        // — is the last page's.
        var pages = pdf.GetPages().ToList();
        var current = (pages[0].Width, pages[0].Height);
        var elements = new List<WordElement>();

        foreach (var page in pages)
        {
            var geometry = (page.Width, page.Height);
            if (!SameGeometry(current, geometry))
            {
                elements.Add(new WordSection
                {
                    PageWidthPt = current.Width,
                    PageHeightPt = current.Height,
                });
                current = geometry;
            }

            elements.AddRange(ReconstructPage(page));
        }

        target.Model.PageWidthPt = current.Width;
        target.Model.PageHeightPt = current.Height;
        target.Model.PageOrientation = current.Width > current.Height
            ? WordPageOrientation.Landscape
            : WordPageOrientation.Portrait;

        MarkHeadings(elements);

        foreach (var element in elements)
            target.Model.Add(element);
    }

    /// <summary>
    /// Two page geometries belong to one group when they are within half a point —
    /// the baseline tolerance's precedent (§9): MediaBox values are exact in
    /// practice, the tolerance is belt-and-braces against a fractional rescale.
    /// </summary>
    private static bool SameGeometry((double Width, double Height) a, (double Width, double Height) b)
        => Math.Abs(a.Width - b.Width) <= 0.5 && Math.Abs(a.Height - b.Height) <= 0.5;

    /// <summary>
    /// Stamps a heading level on every paragraph standing above the document's body
    /// size — the most frequent effective size, body text being the majority in real
    /// documents (a tie takes the smaller size, so fewer paragraphs are promoted). The
    /// larger sizes rank downward into levels 1–9 (v7 §G.1, headings slice — a
    /// heuristic: a PDF carries no style information, the size is the only evidence,
    /// and a one-off larger line is promoted with them; recorded in the plan's §6).
    /// List items are never headings.
    /// </summary>
    private static void MarkHeadings(List<WordElement> elements)
    {
        var sizeCounts = new Dictionary<double, int>();
        foreach (var paragraph in elements.OfType<WordParagraph>())
        {
            if (paragraph.Runs.Count > 0 && paragraph.Runs[0].FontSize is double size)
                sizeCounts[size] = sizeCounts.GetValueOrDefault(size) + 1;
        }

        if (sizeCounts.Count == 0)
            return;

        var bodySize = sizeCounts
            .OrderByDescending(entry => entry.Value)
            .ThenBy(entry => entry.Key)
            .First()
            .Key;

        var headingSizes = sizeCounts.Keys
            .Where(size => size > bodySize)
            .OrderByDescending(size => size)
            .Take(9)
            .ToList();

        foreach (var paragraph in elements.OfType<WordParagraph>())
        {
            if (paragraph.Runs.Count > 0 && paragraph.Runs[0].FontSize is double size)
            {
                var level = headingSizes.FindIndex(candidate => candidate == size);
                if (level >= 0)
                    paragraph.HeadingLevel = level + 1;
            }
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

        foreach (var (element, topPt) in GroupIntoElements(page, LinkMapOf(page)))
            items.Add((topPt, element));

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
    /// Groups a page's letters into flow elements: lines top to bottom, a new paragraph
    /// at every effective-size change (§9.4 — the only boundary the probe could
    /// evidence), and a list item at every line whose first glyphs are a bullet or a
    /// numbered marker (the lists slice — the marker is the only list evidence a PDF
    /// carries, and an item never merges with its neighbours). Each element stands at
    /// its first line's baseline Y — the flow position the page's images are
    /// interleaved against.
    /// </summary>
    private static List<(WordElement Element, double TopPt)> GroupIntoElements(Page page, Dictionary<Letter, string> links)
    {
        var elements = new List<(WordElement Element, double TopPt)>();
        List<WordRun>? current = null;
        double? paragraphSize = null;
        double currentTop = 0;

        void Flush()
        {
            if (current is null)
                return;
            var paragraph = new WordParagraph();
            foreach (var run in current)
                paragraph.AddRun(run);
            elements.Add((paragraph, currentTop));
            current = null;
        }

        foreach (var line in GroupIntoLines(page))
        {
            var runs = RunsOfLine(line, links);
            if (runs.Count == 0)
                continue;

            if (DetectMarker(runs) is { } marker)
            {
                Flush();
                StripMarker(runs, marker.Length);
                if (runs.Count == 0)
                    continue;
                var item = new WordListItem(
                    string.Concat(runs.Select(run => run.Text)), marker.IsNumbered);
                item.SetRuns(runs);
                elements.Add((item, line.Max(letter => letter.Location.Y)));
                continue;
            }

            var size = line[0].PointSize;
            if (current is null || !Nullable.Equals(size, paragraphSize))
            {
                Flush();
                current = new List<WordRun>();
                // The line's top — its highest letter's Y. For a horizontal line
                // this is the baseline every letter shares; for a rotated line it
                // is the top of its extent, the position the flow sorts on.
                currentTop = line.Max(letter => letter.Location.Y);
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

            current!.AddRange(runs);
        }

        Flush();
        return elements;
    }

    /// <summary>
    /// Reads a line's leading glyphs as a list marker: a bullet from the glyph set, or
    /// a numbered marker. Returns whether the item is numbered and how many characters
    /// the marker (with its trailing spaces) spans; <see langword="null"/> when the
    /// line is not a list line.
    /// </summary>
    private static (bool IsNumbered, int Length)? DetectMarker(List<WordRun> runs)
    {
        var text = string.Concat(runs.Select(run => run.Text));
        if (text.Length > 0 && BulletGlyphs.Contains(text[0]))
        {
            var length = text.Length > 1 && (text[1] == ' ' || text[1] == '\t') ? 2 : 1;
            return (false, length);
        }

        var match = NumberMarker.Match(text);
        return match.Success ? (true, match.Length) : null;
    }

    /// <summary>
    /// Removes the marker's leading characters from the line's runs, dropping any run
    /// the removal empties — the marker may be a run of its own (a face of its own) or
    /// the head of the text run.
    /// </summary>
    private static void StripMarker(List<WordRun> runs, int count)
    {
        var remaining = count;
        for (var i = 0; i < runs.Count && remaining > 0; i++)
        {
            var take = Math.Min(remaining, runs[i].Text.Length);
            runs[i].Text = runs[i].Text[take..];
            remaining -= take;
        }
        runs.RemoveAll(run => run.Text.Length == 0);
    }

    /// <summary>
    /// Groups a page's letters into lines, in flow order: top of page first, then
    /// left. Horizontal text bands on its baseline Y (reading order left to
    /// right); <c>Rotate90</c> and <c>Rotate270</c> band on their constant X
    /// (reading order along Y — top to bottom for 90, bottom to top for 270;
    /// probe-measured 2026-12-13 — PdfPig's labels face the text, not the angle
    /// of the matrix). <c>Rotate180</c> and <c>Other</c> (diagonal) are not
    /// reconstructed — recorded in the plan's §6: a diagonal line is usually
    /// chrome (a watermark), and recovering it into the flow would contaminate
    /// the document. The sort is by geometry rather than trusting content order
    /// — the probe saw the two coincide for horizontal text, but PDFs draw text
    /// in any order.
    /// </summary>
    private static List<List<Letter>> GroupIntoLines(Page page)
    {
        var letters = page.Letters.ToList();

        var horizontal = letters
            .Where(letter => letter.TextOrientation == TextOrientation.Horizontal)
            .OrderByDescending(letter => letter.Location.Y)
            .ThenBy(letter => letter.Location.X);

        var rotate90 = letters
            .Where(letter => letter.TextOrientation == TextOrientation.Rotate90)
            .OrderByDescending(letter => letter.Location.X)
            .ThenByDescending(letter => letter.Location.Y);

        var rotate270 = letters
            .Where(letter => letter.TextOrientation == TextOrientation.Rotate270)
            .OrderByDescending(letter => letter.Location.X)
            .ThenBy(letter => letter.Location.Y);

        var lines = new List<List<Letter>>();
        lines.AddRange(BandIntoLines(horizontal, letter => letter.Location.Y));
        lines.AddRange(BandIntoLines(rotate90, letter => letter.Location.X));
        lines.AddRange(BandIntoLines(rotate270, letter => letter.Location.X));

        return [.. lines
            .OrderByDescending(line => line.Max(letter => letter.Location.Y))
            .ThenBy(line => line.Min(letter => letter.Location.X))];
    }

    /// <summary>
    /// Bands an orientation-sorted letter stream into lines: a letter joins the
    /// last line while its band key — the baseline Y for horizontal text, the
    /// constant X for rotated text — stays within the tolerance of the line's
    /// anchor letter.
    /// </summary>
    private static List<List<Letter>> BandIntoLines(
        IEnumerable<Letter> letters, Func<Letter, double> bandKey)
    {
        var lines = new List<List<Letter>>();
        foreach (var letter in letters)
        {
            if (lines.Count > 0 &&
                Math.Abs(bandKey(letter) - bandKey(lines[^1][0])) <= BaselineTolerancePt)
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