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
/// exact baseline Y; a paragraph ends at a size change, at a gap that holds blank
/// lines, or where the next line's first word would not have fitted the column; font
/// names carry a six-letter subset tag and a foundry suffix to strip.
/// </para>
/// <para>
/// The document states no space around its paragraphs. A PDF shows the rendered pitch
/// and says nothing about the space between paragraphs, so leaving the question to the
/// package let the template's own ten points after and 1.15 line answer it — space the
/// source never had. Zero is what the page evidences; the line pitch and the face are
/// left unstated, because a pitch this engine drew is this engine's convention and not
/// the source's.
/// </para>
/// <para>
/// Three things the page does evidence are stated: the left margin, which is where no
/// glyph starts; the blank lines between paragraphs, whose count is the gap divided by
/// the pitch — the height has to come back from an empty paragraph or the page closes
/// up; and where one paragraph ends and the next begins.
/// </para>
/// <para>
/// That last was long recorded as unreadable, §9.4 holding two paragraphs at one size to
/// be geometrically identical to one wrapped paragraph. They are not. A renderer breaks a
/// line at the last word that fits, so the next line's first word <em>not</em> fitting in
/// the column is what a wrap is — and if it would have fit, the renderer would have
/// continued, so the line ended a paragraph. Both directions follow from one measurement,
/// and it needs the column's right edge: the page's width less its leftmost glyph, which
/// is as close as a page gets to stating a margin it does not state. The two anchors
/// tried before it — the page's widest line, and that same edge read as a distance a line
/// may stop short by — failed because a line's own end says nothing about the column.
/// </para>
/// <para>
/// shortcut: the right edge assumes the two side margins are equal, which this CV states
/// (all four 1417 twips) and most documents do; a document whose margins differ splits
/// its paragraphs at the wrong place.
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
    private static readonly char[] BulletGlyphs = ['•', '▪', '·', '●', '○', 'o'];

    /// <summary>
    /// A numbered marker: one to three digits, a period or parenthesis, and no digit
    /// after it (so "3.14 is pi" stays a paragraph), plus any spaces the marker
    /// carries before the text. A PDF's tab to the indent is positioning, not a glyph,
    /// so the space class is belt-and-braces.
    /// </summary>
    private static readonly Regex NumberMarker = new(@"^\d{1,3}[.)](?!\d)[ \t]*");

    /// <summary>
    /// The most thickness a rule may carry in its thin dimension (the tables slice).
    /// The exporter's strokes measure zero; a real PDF's border stroke is a couple of
    /// points at most — 2.5 pt sits above every style the model can state and below
    /// any plausible cell fill or content rectangle.
    /// </summary>
    private const double RuleThicknessPt = 2.5;

    /// <summary>
    /// The shortest a rule may be in its long dimension. Shorter lines are dashes and
    /// decoration, not rules; the grid check below is the real filter, this is the
    /// first line of it.
    /// </summary>
    private const double MinRuleLengthPt = 5.0;

    /// <summary>
    /// Rule positions within this distance of one another are the same boundary
    /// level — segments of one line share an exact position from one layout pass,
    /// the tolerance is belt-and-braces against a fractional rescale (the baseline
    /// tolerance's precedent, doubled).
    /// </summary>
    private const double LevelTolerancePt = 1.0;

    /// <summary>
    /// Rules whose rectangles come within this distance of a group's bounds belong
    /// to the same table. Tables on one page are separated by text (a line pitch at
    /// least), so one point never bridges two of them.
    /// </summary>
    private const double RegionEpsilonPt = 1.0;

    /// <inheritdoc />
    public void Import(WordDocument target, Stream source)
    {
        ArgumentNullException.ThrowIfNull(target);
        ArgumentNullException.ThrowIfNull(source);

        using var pdf = PdfDocument.Open(source, new ParsingOptions { UseLenientParsing = true });

        if (pdf.NumberOfPages == 0)
            return;

        // Page geometry is observable per page (plan §4.6). Every page after the first
        // ends the group before it with a section break (the per-page sections slice —
        // the way Word states a setup that changes mid-document): a PDF page is a page,
        // and without stating the boundary the importer's own reflow runs the rest of
        // the document onto the page the source ended. The break carries the ended
        // geometry, and when the geometry changed the section is the one that says so;
        // the document-global statement — the last section's — is the last page's.
        // Margins are not stated here: the left one is read once, over the whole
        // document, further down.
        var pages = pdf.GetPages().ToList();
        var current = (pages[0].Width, pages[0].Height);
        var elements = new List<WordElement>();

        for (var index = 0; index < pages.Count; index++)
        {
            var page = pages[index];
            var geometry = (page.Width, page.Height);
            if (index > 0 || !SameGeometry(current, geometry))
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

        // The page evidences its own left margin: no glyph starts left of the column,
        // and a line's leftmost glyph is its edge. Stating it matters more than it
        // looks — an unstated margin is this engine's 90 pt, and a column 19 pt
        // narrower than the source's re-wraps every paragraph into more lines, which
        // is pages the source never had. The right margin is *not* evidenced: a line
        // stops at the last word that fits, not at the edge, so it stays unstated
        // rather than guessed. shortcut: a hanging bullet or a negative overhang reads
        // as the margin, upgrade to the modal line start if a document overhangs.
        var leftmost = pages
            .SelectMany(page => page.Letters)
            .Where(letter => letter.TextOrientation == TextOrientation.Horizontal)
            .Select(letter => letter.Location.X)
            .DefaultIfEmpty()
            .Min();
        if (leftmost is double left)
            target.Model.MarginLeftPt = left;

        target.Model.Defaults = new DocumentDefaults(0, 0, null, null, null);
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
    /// Reconstructs one page into flow order: paragraphs, tables and images
    /// interleaved by their vertical position, top of page first. An image's
    /// <c>BoundingBox.Top</c> is the visual top — the §9 probe's glyph boxes put Top
    /// above the baseline — a paragraph stands at its first line's baseline and a
    /// table at its top rule's Y, so the three sort into one flow. A table consumes
    /// the letters inside its grid; the flow never emits them twice.
    /// </summary>
    private static List<WordElement> ReconstructPage(Page page)
    {
        var letters = page.Letters.ToList();
        var links = LinkMapOf(page);
        var tables = DetectTables(page, letters, links);

        var consumed = new HashSet<Letter>(ReferenceEqualityComparer.Instance);
        foreach (var table in tables)
        {
            foreach (var letter in table.Letters)
                consumed.Add(letter);
        }

        var items = new List<(double TopPt, WordElement Element)>();

        foreach (var (element, topPt) in
                 GroupIntoElements(letters, links, consumed, ColumnEdgeOf(page, letters)))
            items.Add((topPt, element));

        foreach (var table in tables)
            items.Add((table.TopPt, table.Table));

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
    /// carries, and an item never merges with its neighbours). Letters a table
    /// consumed are not the flow's — the tables slice excludes them up front. Each
    /// element stands at its first line's baseline Y — the flow position the page's
    /// images and tables are interleaved against.
    /// </summary>
    private static List<(WordElement Element, double TopPt)> GroupIntoElements(
        IReadOnlyList<Letter> letters, Dictionary<Letter, string> links, ISet<Letter> consumed,
        double? columnEdge)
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

        var grouped = GroupIntoLines(letters, consumed);
        var pitch = LinePitchOf(grouped);
        var mark = DominantFaceOf(letters);

        // The column's left edge — where no glyph starts. The bullets' X is measured
        // against it: the level a list item sits at is the rank of its indent among
        // the page's own marker positions, and a line at the edge itself beginning
        // with a letter is prose, not a marker.
        var bodyLeft = HorizontalOf(letters)
            .Select(letter => letter.Location.X)
            .DefaultIfEmpty()
            .Min();
        var levelled = new List<(WordListItem Item, double Delta)>();

        for (var index = 0; index < grouped.Count; index++)
        {
            var line = grouped[index];

            // The line's top: for a horizontal line the baseline every letter
            // shares, for a rotated line the top of its extent — the position
            // the flow sorts on.
            var top = line.Max(letter => letter.Location.Y);

            var runs = RunsOfLine(line, links);
            if (runs.Count == 0)
                continue;

            var lineLeft = line.Min(letter => letter.Location.X);
            if (DetectMarker(runs, lineLeft, bodyLeft) is { } marker)
            {
                Flush();
                StripMarker(runs, marker.Length);
                if (runs.Count == 0)
                    continue;
                var item = new WordListItem(
                    string.Concat(runs.Select(run => run.Text)), marker.IsNumbered);
                item.SetRuns(runs);
                levelled.Add((item, lineLeft - bodyLeft));
                elements.Add((item, top));
                continue;
            }

            var size = line[0].PointSize;
            var previous = index > 0 ? grouped[index - 1] : null;

            // How many blank lines the gap holds. The pitch is measured between lines of
            // one size, so a gap across a size change is that change's own height and not
            // space the source put there; within one size the gap is a whole number of
            // pitches and the blanks are that number less the line between them. A gap of
            // 41.34 pt on a 12.65 pt pitch is three pitches — two blanks, which is what
            // the CV has — and reading it as "a blank line" rather than as a count put
            // one back where the source had two.
            var blanks = pitch is not null && previous is not null &&
                         Nullable.Equals(size, previous[0].PointSize)
                ? (int)Math.Round((TopOf(previous) - top) / pitch.Value) - 1
                : 0;

            if (current is not null && blanks > 0 && previous is not null && pitch is { } step)
            {
                // The document states no space around its paragraphs, so an empty
                // paragraph is the only way to put the height back — without it the whole
                // page closes up. They stand a pitch apart below the line above: at either
                // one's own Y the flow's sort would place them against the wrong neighbour.
                for (var blank = 1; blank <= blanks; blank++)
                    elements.Add((BlankOf(mark), TopOf(previous) - step * blank));
            }

            // This line starts a paragraph when the line above it did not run on into
            // it. The question is asked of the line that begins, against the one before
            // it — asked of the line that ends, it has no next line on the page's last
            // line and the paragraph swallows whatever follows.
            var ended = index > 0 && previous is not null && columnEdge is double edge &&
                        !WrappedOnto(previous, line, edge);

            if (current is null || !Nullable.Equals(size, paragraphSize) || blanks > 0 || ended)
            {
                Flush();
                current = new List<WordRun>();
                currentTop = top;
                paragraphSize = size;
            }

            // A wrapped line loses the space at its break (the probe: lines end at the
            // last glyph of a word), so the separator is restored unless one side of
            // the join already carries it.
            if (current.Count > 0 &&
                !current[^1].Text.EndsWith(' ') && !runs[0].Text.StartsWith(' '))
            {
                runs[0] = WithRestoredSpace(runs[0]);
            }

            current!.AddRange(runs);
        }

        // The markers' indents cluster into the levels: Word steps a list one fixed
        // indent per level, and the page's own X positions state it — the CV's three
        // bullets at +18/+54/+90 pt are ranks 0/1/2. The hanging gap is Word's own
        // quarter inch: the bullet sits at left − gap, which is the X measured, so
        // the text lands one gap past it.
        if (levelled.Count > 0)
        {
            var ranks = LevelsOf(levelled.Select(entry => entry.Delta), topDown: false);
            foreach (var (item, delta) in levelled)
            {
                item.IndentLevel =
                    ranks.FindIndex(rank => Math.Abs(rank - delta) <= LevelTolerancePt);
                item.LeftIndent = delta + BulletGapPt;
                item.HangingIndent = BulletGapPt;
            }
        }

        Flush();
        return elements;
    }

    /// <summary>Word's bullet-to-text gap, a quarter inch — the hanging indent the
    /// numbering part states, and the distance the CV's own bullets measure.</summary>
    private const double BulletGapPt = 18;

    private static double TopOf(List<Letter> line) => line.Max(letter => letter.Location.Y);

    /// <summary>
    /// The right edge of the page's text column. A PDF states no margin, but the left
    /// one is where no glyph starts, and a document's two side margins are equal far
    /// more often than they are not — this CV states all four as 1417 twips — so the
    /// page's width less its leftmost glyph is as close as a page gets to stating the
    /// column's right edge.
    ///
    /// shortcut: a document whose margins differ reads the wrong edge and splits its
    /// paragraphs there, upgrade to stating the margins if a document's are known.
    /// </summary>
    private static double? ColumnEdgeOf(Page page, IReadOnlyList<Letter> letters)
    {
        var left = HorizontalOf(letters)
            .Select(letter => letter.Location.X)
            .DefaultIfEmpty()
            .Min();

        return left is double start ? page.Width - start : null;
    }

    private static IEnumerable<Letter> HorizontalOf(IReadOnlyList<Letter> letters) =>
        letters.Where(letter => letter.TextOrientation == TextOrientation.Horizontal);

    /// <summary>
    /// Whether the line ran onto the next one because the column ran out. A renderer
    /// breaks a line at the last word that fits, so the next line's first word not
    /// fitting in the column — the word plus the space the break consumed — is what a
    /// wrap is. And if it would have fit, the renderer would have continued, so the
    /// line ended a paragraph. Both directions follow from one measurement; the two
    /// anchors tried before it (the page's widest line, and this same edge read as a
    /// distance a line may stop short by) failed because a line's own end says nothing
    /// about the column — it stops at the last word that fits, however short that left.
    /// </summary>
    private static bool WrappedOnto(List<Letter> line, List<Letter> next, double edge) =>
        next.All(letter => letter.TextOrientation == TextOrientation.Horizontal) &&
        EndOf(line) + FirstWordWidth(next) + next[0].PointSize * SpaceFraction > edge;

    /// <summary>
    /// A line's right edge: the furthest its glyphs reach, measured to the end of the
    /// last one rather than to its start — the difference is a glyph's own width, and
    /// the comparison is against the column's edge, which is where the ink stops.
    /// </summary>
    private static double EndOf(List<Letter> line) => line.Max(letter => letter.EndBaseLine.X);

    /// <summary>
    /// How far the line's first word reaches, from its own start to the end of its last
    /// glyph. It is the word the renderer could not place, so it is the width the
    /// column had to have room for.
    /// </summary>
    private static double FirstWordWidth(List<Letter> line)
    {
        var ordered = line.OrderBy(letter => letter.Location.X).ToList();
        var end = ordered[0].EndBaseLine.X;

        foreach (var letter in ordered)
        {
            if (letter.Value.Contains(' '))
                break;

            end = letter.EndBaseLine.X;
        }

        return end - ordered[0].Location.X;
    }

    /// <summary>
    /// The page's line pitch: the distance two consecutive same-size horizontal lines
    /// most often stand apart. A PDF carries no paragraph marks, so a wrapped line and
    /// the next paragraph's first line differ only by the gap between them — the CV
    /// measures a 12.65 pt pitch and a blank paragraph exactly twice that, which is
    /// what makes the gap a boundary at all. Returns <see langword="null"/> when no two
    /// same-size horizontal lines follow one another, leaving the size rule alone.
    /// </summary>
    private static double? LinePitchOf(List<List<Letter>> lines)
    {
        double? previousY = null;
        double? previousSize = null;
        var gaps = new List<double>();

        foreach (var line in lines)
        {
            var size = line[0].PointSize;
            var horizontal = line.All(letter => letter.TextOrientation == TextOrientation.Horizontal);
            if (previousY is { } last && horizontal && Nullable.Equals(size, previousSize))
                gaps.Add(last - TopOf(line));

            previousY = TopOf(line);
            previousSize = size;
        }

        if (gaps.Count == 0)
            return null;

        // Quarter-point buckets: a real pitch repeats to the hundredth, so the mode is
        // the pitch. A tie takes the smaller gap — a wrapped paragraph is likelier.
        return gaps.GroupBy(gap => Math.Round(gap * 4))
            .OrderByDescending(bucket => bucket.Count())
            .ThenBy(bucket => bucket.Key)
            .First().Key / 4.0;
    }

    /// <summary>
    /// Restores the space a wrapped line loses at its break, unless one side of the
    /// join already carries it — the paragraph join and the cell join share it.
    /// </summary>
    private static WordRun WithRestoredSpace(WordRun run) => new(" " + run.Text)
    {
        FontSize = run.FontSize,
        FontName = run.FontName,
        Bold = run.Bold,
        Italic = run.Italic,
        HyperlinkUrl = run.HyperlinkUrl,
    };

    /// <summary>
    /// Reads a line's leading glyphs as a list marker: a bullet from the glyph set, or
    /// a numbered marker. Returns whether the item is numbered and how many characters
    /// the marker (with its trailing spaces) spans; <see langword="null"/> when the
    /// line is not a list line.
    /// </summary>
    private static (bool IsNumbered, int Length)? DetectMarker(
        List<WordRun> runs, double lineLeft, double bodyLeft)
    {
        var text = string.Concat(runs.Select(run => run.Text));
        if (text.Length > 0 && BulletGlyphs.Contains(text[0])
            // 'o' is Word's second-level marker and an ordinary letter both. Two
            // things say a line beginning with it is prose, not a marker: it sits at
            // the column's left edge ("octobre 2025" running on from the line above,
            // the CV's page 2), or the letter follows it unbroken ("opérations"
            // wrapping at the bullet's column, the same page). Word's own marker is
            // followed by a space or a capital, never by a lower-case letter.
            && (text[0] != 'o'
                || (lineLeft > bodyLeft + LevelTolerancePt
                    && !(text.Length > 1 && char.IsLower(text[1])))))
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
    private static List<List<Letter>> GroupIntoLines(IReadOnlyList<Letter> letters, ISet<Letter> consumed)
    {
        var active = letters.Where(letter => !consumed.Contains(letter)).ToList();

        var horizontal = active
            .Where(letter => letter.TextOrientation == TextOrientation.Horizontal)
            .OrderByDescending(letter => letter.Location.Y)
            .ThenBy(letter => letter.Location.X);

        var rotate90 = active
            .Where(letter => letter.TextOrientation == TextOrientation.Rotate90)
            .OrderByDescending(letter => letter.Location.X)
            .ThenByDescending(letter => letter.Location.Y);

        var rotate270 = active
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
            var font = StripResourceSuffixes(StripSubsetPrefix(letter.FontName));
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
    /// A blank line stands at the paragraph mark's face, and the mark is the only thing
    /// an empty paragraph has. The CV states one on every paragraph — <c>(Arial, 11)</c>
    /// — so a blank left faceless falls to the engine's default and measures 11.00 pt
    /// where the text around it measures 12.65, which is 2.43 pt short on every blank
    /// line of the document. The page's dominant face is what its mark says.
    /// </summary>
    private static WordParagraph BlankOf((string Face, double Size)? mark) =>
        mark is { } face
            ? new() { MarkFontName = face.Face, MarkFontSizePt = face.Size }
            : new();

    /// <summary>
    /// The face the page's glyphs most often carry, with its size: the face a paragraph
    /// with no runs of its own would be drawn in. Null on a page with no glyphs, where
    /// there is no blank line either and no face to state.
    /// </summary>
    private static (string Face, double Size)? DominantFaceOf(IReadOnlyList<Letter> letters)
    {
        var dominant = letters
            .GroupBy(letter => (
                Face: StripResourceSuffixes(StripSubsetPrefix(letter.FontName)),
                Size: letter.PointSize))
            .OrderByDescending(group => group.Count())
            .ToList();

        return dominant.Count == 0
            ? null
            : (dominant[0].Key.Face, dominant[0].Key.Size);
    }

    /// <summary>
    /// The emphasis and foundry suffixes a PDF's font resource name carries and the
    /// family name does not. A PDF names its fonts by PostScript resource name —
    /// <c>AAAAAA+Arial-BoldMT</c> — while the family Word writes is <c>Arial</c>: the
    /// tag is the subset's, <c>MT</c>/<c>MS</c>/<c>PS</c>/<c>OT</c> the foundry's, and
    /// the emphasis is already read off the glyph's own font details, so writing
    /// <c>Arial-Bold</c> as the family would state the weight twice. The suffixes are
    /// matched in upper case at the end of the name only, which no common family
    /// reaches.
    ///
    /// <c>MS</c> is deliberately not one of them: a family may genuinely end in it —
    /// TrebuchetMS is the PostScript name of "Trebuchet MS" — and stripping it would
    /// write a name that is wrong rather than merely unresolved. A per-family table
    /// maps the names that need it.
    /// </summary>
    private static string StripResourceSuffixes(string fontName)
    {
        var name = fontName;

        // The foundry's suffix goes first: it glues to the emphasis rather than
        // standing behind it, so "Arial-BoldMT" is BoldMT and not Bold then MT.
        foreach (var suffix in FoundrySuffixes)
        {
            if (name.EndsWith(suffix, StringComparison.Ordinal) && name.Length > suffix.Length)
            {
                name = name[..^suffix.Length];
                break;
            }
        }

        while (true)
        {
            var dash = name.LastIndexOf('-');
            if (dash < 0 || !EmphasisSuffixes.Contains(name[(dash + 1)..]))
                break;

            name = name[..dash];
        }

        return FamilyNames.TryGetValue(name, out var family) ? family : name;
    }

    /// <summary>
    /// The space a wrap consumed, as a fraction of the size. The renderer broke at the
    /// last word that fits, so what did not fit was the next word *and* the space
    /// before it; a third of the size is what a space runs to in the faces a document
    /// like this one is set in.
    /// </summary>
    private const double SpaceFraction = 0.3;

    private static readonly HashSet<string> EmphasisSuffixes =
        ["BoldItalic", "BoldOblique", "Italic", "Oblique", "Bold", "Regular"];

    private static readonly string[] FoundrySuffixes = ["MT", "PS", "OT"];

    /// <summary>
    /// PostScript resource names that map to a different family name. The PDF names
    /// fonts by their PostScript name, which is not always the family name Word
    /// recognises — "TrebuchetMS" is the PostScript name of "Trebuchet MS", and
    /// writing it as the family would leave the face unresolved.
    /// </summary>
    private static readonly Dictionary<string, string> FamilyNames = new()
    {
        ["TrebuchetMS"] = "Trebuchet MS",
        ["CourierNew"] = "Courier New",
        ["TimesNewRoman"] = "Times New Roman",
    };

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

    /// <summary>
    /// Detects the tables on a page (the tables slice — the last §G.1 slice). The
    /// evidence is the drawn rules: <c>Page.Paths</c> exposes every painted path,
    /// and a rule is a thin long rectangle — a stroked or filled line, never a clip.
    /// The rules group into tables by proximity, each group's horizontal and
    /// vertical positions cluster into boundary levels, and a group is a table only
    /// when it states at least two row and two column boundaries (a bordered
    /// paragraph's four lines — two of each — stay a paragraph; recorded in the
    /// plan's §6). The letters whose positions fall inside the grid are consumed —
    /// the flow must not emit them twice — and each cell keeps the run formatting
    /// its letters carry. A table that spans pages is two tables (the reconstruction
    /// is per page); borderless tables carry no rules and stay text; an underline
    /// inside a cell is a rule and may split the row — all recorded.
    /// </summary>
    private static List<TableRegion> DetectTables(
        Page page, IReadOnlyList<Letter> letters, Dictionary<Letter, string> links)
    {
        var rules = RulesOf(page);
        if (rules.Count < 6)
            return [];

        var regions = new List<TableRegion>();
        foreach (var group in GroupRules(rules))
        {
            var rows = LevelsOf(group.Where(rule => rule.IsHorizontal).Select(rule => rule.Pos), topDown: true);
            var columns = LevelsOf(group.Where(rule => !rule.IsHorizontal).Select(rule => rule.Pos), topDown: false);
            if (rows.Count < 3 || columns.Count < 3)
                continue;

            var cells = new Dictionary<(int Row, int Column), List<Letter>>();
            var consumed = new HashSet<Letter>(ReferenceEqualityComparer.Instance);
            foreach (var letter in letters)
            {
                if (letter.TextOrientation != TextOrientation.Horizontal)
                    continue;

                var row = BandIndex(rows, letter.Location.Y, topDown: true);
                var column = BandIndex(columns, letter.Location.X, topDown: false);
                if (row < 0 || column < 0)
                    continue;

                if (!cells.TryGetValue((row, column), out var cellLetters))
                {
                    cellLetters = [];
                    cells[(row, column)] = cellLetters;
                }
                cellLetters.Add(letter);
                consumed.Add(letter);
            }

            if (cells.Count == 0)
                continue;

            regions.Add(new TableRegion(rows[0], BuildTable(rows, columns, cells, links), consumed));
        }

        return regions;
    }

    /// <summary>
    /// Reads the page's painted paths as rules: a path that is not a clip, whose
    /// subpath's bounding rectangle is thin in one dimension and long in the other.
    /// A horizontal rule's <see cref="Rule.Pos"/> is its Y and its Start/End the X
    /// extent; a vertical rule's Pos is its X and its Start/End the Y extent, bottom
    /// to top. Duplicate rectangles (shared edges drawn twice) survive as duplicates —
    /// the record's value equality lets the grouping dedupe them.
    /// </summary>
    private static List<Rule> RulesOf(Page page)
    {
        var rules = new List<Rule>();
        foreach (var path in page.Paths)
        {
            if (path.IsClipping)
                continue;

            for (var i = 0; i < path.Count; i++)
            {
                if (path[i].GetBoundingRectangle() is not { } rectangle)
                    continue;

                if (rectangle.Height <= RuleThicknessPt && rectangle.Width >= MinRuleLengthPt)
                    rules.Add(new Rule(true, (rectangle.Top + rectangle.Bottom) / 2, rectangle.Left, rectangle.Right));
                else if (rectangle.Width <= RuleThicknessPt && rectangle.Height >= MinRuleLengthPt)
                    rules.Add(new Rule(false, (rectangle.Left + rectangle.Right) / 2, rectangle.Bottom, rectangle.Top));
            }
        }

        return rules;
    }

    /// <summary>
    /// Groups the page's rules into tables by proximity: a rule joins a group while
    /// its rectangle comes within <see cref="RegionEpsilonPt"/> of the group's
    /// bounds, and the group's bounds grow to absorb it until none grows. Rules of
    /// one table touch — a vertical rule's end is a horizontal rule's Y — while two
    /// tables on a page are separated by at least a line of text, so the closure
    /// never bridges them.
    /// </summary>
    private static List<List<Rule>> GroupRules(List<Rule> rules)
    {
        var groups = new List<List<Rule>>();
        var placed = new HashSet<Rule>();

        foreach (var rule in rules)
        {
            if (!placed.Add(rule))
                continue;

            var group = new List<Rule> { rule };
            var grew = true;
            while (grew)
            {
                grew = false;
                var bounds = BoundsOf(group);
                foreach (var other in rules)
                {
                    if (placed.Contains(other) || !Touches(bounds, other))
                        continue;
                    group.Add(other);
                    placed.Add(other);
                    grew = true;
                }
            }

            groups.Add(group);
        }

        return groups;
    }

    /// <summary>The bounding box of a group's rules, in page coordinates.</summary>
    private static (double MinX, double MinY, double MaxX, double MaxY) BoundsOf(List<Rule> rules)
    {
        var minX = double.MaxValue;
        var minY = double.MaxValue;
        var maxX = double.MinValue;
        var maxY = double.MinValue;

        foreach (var rule in rules)
        {
            var (x0, y0, x1, y1) = RectangleOf(rule);
            minX = Math.Min(minX, x0);
            maxX = Math.Max(maxX, x1);
            minY = Math.Min(minY, y0);
            maxY = Math.Max(maxY, y1);
        }

        return (minX, minY, maxX, maxY);
    }

    /// <summary>Whether a rule's rectangle comes within the epsilon of a group's bounds.</summary>
    private static bool Touches((double MinX, double MinY, double MaxX, double MaxY) bounds, Rule rule)
    {
        var (x0, y0, x1, y1) = RectangleOf(rule);
        return x0 <= bounds.MaxX + RegionEpsilonPt && x1 >= bounds.MinX - RegionEpsilonPt
            && y0 <= bounds.MaxY + RegionEpsilonPt && y1 >= bounds.MinY - RegionEpsilonPt;
    }

    /// <summary>A rule's rectangle: a horizontal rule is flat in Y, a vertical rule in X.</summary>
    private static (double X0, double Y0, double X1, double Y1) RectangleOf(Rule rule)
        => rule.IsHorizontal
            ? (rule.Start, rule.Pos, rule.End, rule.Pos)
            : (rule.Pos, rule.Start, rule.Pos, rule.End);

    /// <summary>
    /// Clusters rule positions into boundary levels: sorted (top-down for rows,
    /// left-first for columns), consecutive positions within the tolerance are one
    /// level — the segments of one line share a position from one layout pass.
    /// </summary>
    private static List<double> LevelsOf(IEnumerable<double> positions, bool topDown)
    {
        var sorted = topDown
            ? positions.OrderByDescending(position => position)
            : positions.OrderBy(position => position);

        var levels = new List<double>();
        foreach (var position in sorted)
        {
            if (levels.Count == 0 || Math.Abs(position - levels[^1]) > LevelTolerancePt)
                levels.Add(position);
        }

        return levels;
    }

    /// <summary>
    /// The band a value falls in, or -1 when it falls outside the levels. Row levels
    /// run top first: a letter's baseline is at or below the band's top rule and
    /// above its bottom. Column levels run left first: a letter's X is at or right
    /// of the band's left rule and left of its right.
    /// </summary>
    private static int BandIndex(List<double> levels, double value, bool topDown)
    {
        for (var i = 0; i + 1 < levels.Count; i++)
        {
            if (topDown
                    ? value <= levels[i] && value > levels[i + 1]
                    : value >= levels[i] && value < levels[i + 1])
                return i;
        }

        return -1;
    }

    /// <summary>
    /// Builds the model table: single borders on every side (the rules were drawn,
    /// so the table states them), the column widths from the boundary levels, and
    /// one row per band pair. A cell with no letters stays an empty cell.
    /// </summary>
    private static WordTable BuildTable(
        List<double> rows, List<double> columns,
        Dictionary<(int Row, int Column), List<Letter>> cells, Dictionary<Letter, string> links)
    {
        var table = new WordTable();
        table.Borders(WordBorder.Single);

        var widths = new double[columns.Count - 1];
        for (var i = 0; i < widths.Length; i++)
            widths[i] = columns[i + 1] - columns[i];
        table.ColumnWidths(widths);

        for (var row = 0; row + 1 < rows.Count; row++)
        {
            var rowCells = new List<WordCell>();
            for (var column = 0; column < widths.Length; column++)
            {
                var cell = new WordCell(string.Empty);
                if (cells.TryGetValue((row, column), out var letters))
                    cell.Elements.Add(CellOf(letters, links));
                rowCells.Add(cell);
            }

            table.AddRow(new WordRow(rowCells));
        }

        return table;
    }

    /// <summary>
    /// Reads one cell's letters into a paragraph: banded into lines on the baseline
    /// Y (a wrapped cell keeps its line breaks as run joins), each line split into
    /// runs wherever the size, family, bold/italic state or covering link changes —
    /// the same reading the flow gives a paragraph, restricted to the cell.
    /// </summary>
    private static WordParagraph CellOf(List<Letter> letters, Dictionary<Letter, string> links)
    {
        var paragraph = new WordParagraph();
        var ordered = letters
            .OrderByDescending(letter => letter.Location.Y)
            .ThenBy(letter => letter.Location.X);

        foreach (var line in BandIntoLines(ordered, letter => letter.Location.Y))
        {
            var runs = RunsOfLine(line, links);
            if (paragraph.Runs.Count > 0 && runs.Count > 0 &&
                !paragraph.Runs[^1].Text.EndsWith(' ') && !runs[0].Text.StartsWith(' '))
            {
                runs[0] = WithRestoredSpace(runs[0]);
            }

            foreach (var run in runs)
                paragraph.AddRun(run);
        }

        return paragraph;
    }

    /// <summary>
    /// One drawn rule: a thin long rectangle from the page's paths. A horizontal
    /// rule's <see cref="Pos"/> is its Y and its Start/End its X extent; a vertical
    /// rule's Pos is its X and its Start/End its Y extent, bottom to top.
    /// </summary>
    private sealed record Rule(bool IsHorizontal, double Pos, double Start, double End);

    /// <summary>
    /// A detected table: its flow position (the top rule's Y), the model table, and
    /// the letters it consumed — the flow never emits them twice.
    /// </summary>
    private sealed record TableRegion(double TopPt, WordTable Table, HashSet<Letter> Letters);
}