using FluentDocx.Model;
using SkiaSharp;

namespace FluentDocx.Rendering;

/// <summary>
/// One unit the composer flows into pages: a laid-out paragraph, a rule, an image, a
/// table or a hard page break. A block knows its height and its spacing; how it is
/// painted belongs to the renderer, never to the block.
/// </summary>
internal abstract class LayoutBlock
{
    /// <summary>The block's content height in points, spacing excluded.</summary>
    public double HeightPt { get; init; }

    /// <summary>The space above the block, in points.</summary>
    public double SpacingBeforePt { get; init; }

    /// <summary>The space below the block, in points.</summary>
    public double SpacingAfterPt { get; init; }
}

/// <summary>A paragraph, already wrapped into lines by the line engine.</summary>
internal sealed class ParagraphBlock : LayoutBlock
{
    /// <summary>The wrapped lines, in reading order.</summary>
    public IReadOnlyList<LaidLine> Lines { get; init; } = [];

    /// <summary>Whether the paragraph stays with the next one (<c>w:keepNext</c>).</summary>
    public bool KeepWithNext { get; init; }

    /// <summary>Whether the paragraph's lines stay together (<c>w:keepLines</c>).</summary>
    public bool KeepLines { get; init; }

    /// <summary>Whether the paragraph starts a new page (<c>w:pageBreakBefore</c>).</summary>
    public bool PageBreakBefore { get; init; }

    /// <summary>
    /// Whether the paragraph carries no ink at all — its lines are blank marks. A
    /// paragraph whose whole content is a page break is one of these: Word ends the
    /// page at the break and leaves no mark line behind it.
    /// </summary>
    internal bool IsInkless => Lines.Count > 0 && Lines.All(line => line.Fragments.Count == 0);

    /// <summary>
    /// The paragraph's own borders (<c>w:pBdr</c>), one entry per stated side; empty when
    /// the paragraph states none. The renderer draws them as the box around the text.
    /// </summary>
    public IReadOnlyDictionary<WordBorderSide, SideBorder> Borders { get; init; } = NoBorders;

    /// <summary>The left indent the border box starts at, in points.</summary>
    public double LeftIndentPt { get; init; }

    /// <summary>The right indent the border box ends at, in points.</summary>
    public double RightIndentPt { get; init; }

    /// <summary>The empty border map a paragraph that states none carries.</summary>
    private static readonly IReadOnlyDictionary<WordBorderSide, SideBorder> NoBorders =
        new Dictionary<WordBorderSide, SideBorder>();
}

/// <summary>A horizontal rule — a line, not a box.</summary>
internal sealed class RuleBlock : LayoutBlock
{
    /// <summary>The line's weight in points.</summary>
    public double WeightPt { get; init; }

    /// <summary>The line's colour, or null for black.</summary>
    public WordColor? Color { get; init; }
}

/// <summary>An inline image at its resolved size.</summary>
internal sealed class ImageBlock : LayoutBlock
{
    /// <summary>The image element the renderer decodes and draws.</summary>
    public WordImage Image { get; init; } = null!;

    /// <summary>The drawn width in points — the model's stated width or the intrinsic one.</summary>
    public double WidthPt { get; init; }
}

/// <summary>
/// A table, already laid out: the grid, the rows as break units, the merges and the
/// frame all decided by <see cref="TableLayout"/>. The composer flows its rows; the
/// renderer draws them.
/// </summary>
internal sealed class TableBlock : LayoutBlock
{
    /// <summary>The laid-out table.</summary>
    public LaidTable Table { get; init; } = null!;
}

/// <summary>A hard page break — a <see cref="WordSection"/>.</summary>
internal sealed class PageBreakBlock : LayoutBlock
{
    /// <summary>
    /// The geometry of the section the break opens, or null when it states none — the
    /// flow keeps the geometry it has, the way a section that states no <c>w:pgSz</c>
    /// keeps the document's.
    /// </summary>
    public PageGeometry? Geometry { get; init; }

    /// <summary>
    /// The header of the section the break opens, or null when it states none — the
    /// flow keeps the header it has, the way Word's sections inherit the one above.
    /// </summary>
    public PageChrome? Header { get; init; }

    /// <summary>The footer of the section the break opens, or null when it states none.</summary>
    public PageChrome? Footer { get; init; }
}

/// <summary>
/// Turns the model's elements into the blocks the composer flows: every element goes
/// through the same polymorphic dispatch the serializers use, so a new element type
/// needs a new <c>Visit</c> overload here and nowhere else in the loop.
/// </summary>
/// <remarks>
/// <para>
/// Everything that is not a paragraph, a rule, an image, a table or a section break —
/// a list item, a hyperlink, a field, a note, a comment, a content control, a table of
/// contents, a bookmark, a revision — becomes a paragraph block carrying the same
/// inline text the QuestPDF path shipped, so nothing the old engine rendered is lost
/// when the two engines sit side by side.
/// </para>
/// </remarks>
internal sealed class BlockLayout : IElementVisitor
{
    /// <summary>Word's default hyperlink blue — the colour a link is shown in.</summary>
    private static readonly RunDecorations LinkDecorations = new(
        WordColor.FromRgb(0x05, 0x63, 0xC1), true, WordUnderline.Single, false, false, null);

    private readonly TextLineLayout _lineLayout;
    private readonly TableLayout _tableLayout;
    private PageGeometry _geometry;
    private readonly IReadOnlyDictionary<string, WordStyle> _styles;
    private readonly List<LayoutBlock> _blocks = new();
    private int _footnoteCounter;
    private int _endnoteCounter;
    private int _numberCounter;

    /// <summary>
    /// Creates a block layout over a page box, measuring text through
    /// <paramref name="measurer"/> and resolving styles from <paramref name="styles"/>.
    /// </summary>
    /// <param name="measurer">The text engine to measure against.</param>
    /// <param name="geometry">The page the blocks flow into.</param>
    /// <param name="styles">The registered styles, keyed by name.</param>
    /// <exception cref="ArgumentNullException">Any argument is null.</exception>
    public BlockLayout(
        ITextMeasurer measurer, PageGeometry geometry,
        IReadOnlyDictionary<string, WordStyle> styles,
        double defaultFontSizePt = RunResolver.DefaultFontSizePt)
    {
        ArgumentNullException.ThrowIfNull(measurer);
        ArgumentNullException.ThrowIfNull(geometry);
        ArgumentNullException.ThrowIfNull(styles);

        _lineLayout = new TextLineLayout(measurer);
        _tableLayout = new TableLayout(measurer, styles);
        _geometry = geometry;
        _styles = styles;
        _defaultFontSizePt = defaultFontSizePt;
    }

    /// <summary>
    /// The size a run resolves to when neither the run, nor its paragraph, nor its style
    /// states one — the document's own default, which a loaded package states under
    /// <c>w:docDefaults</c> and a created document leaves at the engine's.
    /// </summary>
    private readonly double _defaultFontSizePt;

    /// <summary>
    /// Fills the base's size with the document's default when the base states none, so the
    /// chain ends at what the document says rather than at the engine's convention.
    /// </summary>
    private RunResolver.BaseFormatting WithDocumentDefault(RunResolver.BaseFormatting baseFormatting)
        => baseFormatting.FontSize is null
            ? baseFormatting with { FontSize = _defaultFontSizePt }
            : baseFormatting;

    /// <summary>Lays <paramref name="elements"/> out into the blocks they become.</summary>
    /// <param name="elements">The document's elements, in order.</param>
    /// <returns>The blocks, in document order.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="elements"/> is null.</exception>
    public IReadOnlyList<LayoutBlock> Layout(IReadOnlyList<WordElement> elements)
    {
        ArgumentNullException.ThrowIfNull(elements);

        _blocks.Clear();
        _footnoteCounter = 0;
        _endnoteCounter = 0;
        _numberCounter = 0;

        return LayoutRange(elements, _geometry);
    }

    /// <summary>
    /// Lays one section's elements out into the blocks they become, at the geometry that
    /// section states: the counters keep running across the calls — a numbered list and
    /// the note numbers carry over a section break, the way Word carries them — while the
    /// box the text wraps into and the tables size against is this section's.
    /// </summary>
    /// <param name="elements">The section's elements, in order.</param>
    /// <param name="geometry">The geometry the section states.</param>
    /// <returns>The blocks this call added, in order — the ones already laid stay laid.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="elements"/> is null.</exception>
    internal IReadOnlyList<LayoutBlock> LayoutRange(IReadOnlyList<WordElement> elements, PageGeometry geometry)
    {
        ArgumentNullException.ThrowIfNull(elements);
        ArgumentNullException.ThrowIfNull(geometry);

        _geometry = geometry;

        // The caller appends what comes back to the blocks it already holds, so the
        // return is this range's alone: handing back the whole accumulated list made a
        // second section re-append the first one's, and a third re-append both — the
        // page count grew with the square of the section count.
        var laid = _blocks.Count;

        foreach (var element in elements)
        {
            // A numbered list's counter runs over consecutive numbered items and
            // resets at anything else — Word restarts a list when another element
            // breaks it.
            if (element is not WordListItem { IsNumbered: true })
                _numberCounter = 0;

            element.Accept(this, null);
        }

        return _blocks.GetRange(laid, _blocks.Count - laid);
    }

    /// <inheritdoc/>
    public void Visit(WordParagraph paragraph, IRenderTarget? target)
        => _blocks.Add(LayoutParagraph(paragraph));

    /// <inheritdoc/>
    public void Visit(WordTable table, IRenderTarget? target)
    {
        var laid = _tableLayout.LayOut(table, _geometry.ContentWidth);
        _blocks.Add(new TableBlock
        {
            HeightPt = laid.Rows.Sum(row => row.Height),
            Table = laid,
        });
    }

    /// <inheritdoc/>
    public void Visit(WordRule rule, IRenderTarget? target)
        => _blocks.Add(new RuleBlock
        {
            HeightPt = rule.Weight,
            WeightPt = rule.Weight,
            Color = rule.Color,
        });

    /// <inheritdoc/>
    public void Visit(WordSection section, IRenderTarget? target)
        => _blocks.Add(new PageBreakBlock());

    /// <inheritdoc/>
    public void Visit(WordImage image, IRenderTarget? target)
        => _blocks.Add(LayoutImage(image));

    /// <inheritdoc/>
    public void Visit(WordHyperlink hyperlink, IRenderTarget? target)
        => _blocks.Add(InlineBlock(hyperlink.Text, LinkDecorations));

    /// <inheritdoc/>
    public void Visit(WordListItem listItem, IRenderTarget? target)
    {
        if (listItem.IsNumbered)
        {
            _blocks.Add(ListItemBlock(listItem, $"{++_numberCounter}.", null));
            return;
        }

        var (glyph, family) = BulletMarker(listItem);
        _blocks.Add(ListItemBlock(listItem, glyph, family));
    }

    /// <summary>
    /// The marker a bullet item carries: the glyph the document's numbering states
    /// in <c>w:lvlText</c>, translated out of the private-use band when the marker
    /// font is Symbol or Wingdings — the engine substitutes those faces anyway, and
    /// the translated character is the one any face draws. A marker the translation
    /// leaves alone keeps the family the level states; a translated one — or none
    /// stated — takes the item's own face, the engine's bullet when nothing is.
    /// </summary>
    private static (string Glyph, string? Family) BulletMarker(WordListItem item)
    {
        if (string.IsNullOrEmpty(item.MarkerGlyph))
            return ("•", null);

        var glyph = item.MarkerGlyph
            .Replace('', '•')  // Symbol bullet
            .Replace('', '▪'); // Wingdings square

        return glyph == item.MarkerGlyph
            ? (glyph, item.MarkerFontName)
            : (glyph, null);
    }

    /// <inheritdoc/>
    public void Visit(WordField field, IRenderTarget? target)
        => _blocks.Add(InlineBlock(FieldText(field)));

    /// <inheritdoc/>
    public void Visit(WordBookmark bookmark, IRenderTarget? target)
        => _blocks.Add(InlineBlock(bookmark.Text ?? string.Empty));

    /// <inheritdoc/>
    public void Visit(WordFootnote footnote, IRenderTarget? target)
    {
        var number = footnote.ReferenceNumber > 0 ? footnote.ReferenceNumber : ++_footnoteCounter;
        _blocks.Add(InlineBlock($"{number}. {footnote.Text ?? string.Empty}"));
    }

    /// <inheritdoc/>
    public void Visit(WordEndnote endnote, IRenderTarget? target)
    {
        var number = endnote.ReferenceNumber > 0 ? endnote.ReferenceNumber : ++_endnoteCounter;
        _blocks.Add(InlineBlock($"{number}. {endnote.Text ?? string.Empty}"));
    }

    /// <inheritdoc/>
    public void Visit(WordComment comment, IRenderTarget? target)
    {
        var author = string.IsNullOrWhiteSpace(comment.Author) ? null : $" — {comment.Author}";
        _blocks.Add(InlineBlock($"[comment{author}] {comment.Text ?? string.Empty}"));
    }

    /// <inheritdoc/>
    public void Visit(WordContentControl control, IRenderTarget? target)
    {
        var label = string.IsNullOrWhiteSpace(control.Alias)
            ? control.Tag
            : $"{control.Tag} — {control.Alias}";
        _blocks.Add(InlineBlock($"[{label}] {control.Text}"));
    }

    /// <inheritdoc/>
    public void Visit(WordTableOfContents toc, IRenderTarget? target)
        => _blocks.Add(InlineBlock(toc.Placeholder ?? "Table of contents."));

    /// <inheritdoc/>
    public void Visit(WordRevision revision, IRenderTarget? target)
    {
        var author = string.IsNullOrWhiteSpace(revision.Author) ? null : $" — {revision.Author}";
        var kind = revision.Kind == WordRevisionKind.Insertion ? "insertion" : "deletion";
        _blocks.Add(InlineBlock($"[{kind}{author}] {revision.Text}"));
    }

    /// <summary>
    /// Lays one paragraph out: its runs resolved against the paragraph and the
    /// paragraph's style or heading level, then wrapped into the page's content box.
    /// </summary>
    private ParagraphBlock LayoutParagraph(WordParagraph paragraph)
    {
        var baseFormatting = WithDocumentDefault(RunResolver.ResolveBase(paragraph, _styles));

        var runs = new List<ResolvedRun>(paragraph.Runs.Count);
        foreach (var run in paragraph.Runs)
            runs.Add(RunResolver.Resolve(run, paragraph, baseFormatting));

        var options = new TextLayoutOptions
        {
            Width = _geometry.ContentWidth,
            LeftIndent = paragraph.LeftIndent ?? 0,
            RightIndent = paragraph.RightIndent ?? 0,
            // A hanging indent is a first-line indent back past the left margin:
            // the first line starts left of the rest and is that much wider.
            FirstLineIndent = paragraph.FirstLineIndent
                ?? (paragraph.HangingIndent is double hanging ? -hanging : null),
            Alignment = paragraph.Alignment ?? baseFormatting.Alignment ?? WordAlignment.Left,
            LineSpacing = paragraph.LineSpacing,
            LineSpacingRule = paragraph.LineSpacingRule,
            // IList does not inherit IReadOnlyList — the stops are copied, not cast.
            TabStops = paragraph.TabStops.ToList(),
            // An empty paragraph still stands at one line of the mark's face: the face
            // w:pPr/w:rPr states when it states one, the paragraph's own face otherwise.
            EmptyLineFont = new FontSpec(
                paragraph.MarkFontName ?? baseFormatting.FontName,
                baseFormatting.Bold, baseFormatting.Italic,
                paragraph.MarkFontSizePt ?? baseFormatting.FontSize
                    ?? RunResolver.DefaultFontSizePt, 0),
        };

        var lines = _lineLayout.LayOut(runs, options);

        return new ParagraphBlock
        {
            HeightPt = lines.Sum(line => line.Height),
            SpacingBeforePt = paragraph.SpacingBefore ?? 0,
            SpacingAfterPt = paragraph.SpacingAfter ?? 0,
            Lines = lines,
            KeepWithNext = paragraph.KeepWithNext,
            KeepLines = paragraph.KeepLines,
            PageBreakBefore = paragraph.PageBreakBefore,
            // A loaded document states its section rules as w:pBdr; the renderer draws
            // them as the box around the text, so the block carries the stated sides.
            Borders = new Dictionary<WordBorderSide, SideBorder>(paragraph.BorderSides),
            LeftIndentPt = paragraph.LeftIndent ?? 0,
            RightIndentPt = paragraph.RightIndent ?? 0,
        };
    }

    /// <summary>
    /// Resolves an image's drawn size: the model's stated width and height when it
    /// states them, else the intrinsic size decoded from the bytes — pixels to points
    /// at 96 DPI, the resolution Word assumes for an image that carries no extent. A
    /// width alone scales the height by the aspect; an undecodable image lays out at
    /// zero rather than losing the document.
    /// </summary>
    private LayoutBlock LayoutImage(WordImage image)
    {
        double width = image.WidthPt ?? 0;
        double height = image.HeightPt ?? 0;

        if (width <= 0 || height <= 0)
        {
            using var decoded = SKImage.FromEncodedData(image.Data);
            if (decoded is not null)
            {
                double intrinsicWidth = decoded.Width * 0.75;
                double intrinsicHeight = decoded.Height * 0.75;

                width = image.WidthPt ?? intrinsicWidth;
                height = image.HeightPt ??
                    (image.WidthPt is double stated
                        ? intrinsicHeight * (stated / intrinsicWidth)
                        : intrinsicHeight);
            }
        }

        return new ImageBlock { Image = image, HeightPt = height, WidthPt = width };
    }

    /// <summary>
    /// Word's default list indent: a quarter of an inch, hanging — the marker sits at the
    /// left and the wrapped text aligns after it, the way Word wraps a list rather than
    /// running the text back under the marker.
    /// </summary>
    private const double ListIndentPt = 18.0;

    /// <summary>
    /// A list item: the marker, a tab to the indent, then the text — laid out with a
    /// hanging indent so the wrapped lines align at the indent, not under the marker.
    /// </summary>
    private ParagraphBlock ListItemBlock(WordListItem item, string marker, string? markerFont)
    {
        // The item's runs are what its text is written in. An item built through
        // AddBullet(text) carries none, and reduces to the single run it was built from —
        // resolved against the family and the size the document's layers state, so a
        // bullet loaded from a document comes back in that document's face rather than
        // in the engine's default at the engine's default size.
        var baseFormatting = new RunResolver.BaseFormatting(
            Bold: false, Italic: false,
            FontSize: item.InheritedFontSize ?? _defaultFontSizePt,
            FontName: item.InheritedFontName,
            Color: null, Alignment: null);

        ResolvedRun[] runs;
        if (item.Runs.Count > 0)
        {
            var resolved = new List<ResolvedRun>(item.Runs.Count + 1);
            foreach (var run in item.Runs)
                resolved.Add(RunResolver.Resolve(run, baseFormatting));

            // The tab to the indent goes ahead of the item's own text; the marker is a
            // run of its own so it can stand in a face of its own.
            var first = resolved[0];
            resolved[0] = new ResolvedRun
            {
                Text = "\t" + first.Text,
                Font = first.Font,
                VerticalText = first.VerticalText,
                Decorations = first.Decorations,
            };

            runs = [MarkerRun(marker, markerFont, first.Font), .. resolved];
        }
        else
        {
            var font = new FontSpec(
                baseFormatting.FontName, false, false,
                baseFormatting.FontSize ?? RunResolver.DefaultFontSizePt, 0);

            runs =
            [
                MarkerRun(marker, markerFont, font),
                new ResolvedRun
                {
                    Text = "\t" + (item.Text ?? string.Empty),
                    Font = font,
                },
            ];
        }

        var lines = _lineLayout.LayOut(
            runs,
            new TextLayoutOptions
            {
                Width = _geometry.ContentWidth,
                LeftIndent = item.LeftIndent ?? ListIndentPt,
                // A hanging indent is a first-line indent back past the left margin: the
                // first line starts at the left and is that much wider.
                FirstLineIndent = -(item.HangingIndent ?? ListIndentPt),
                // The tab after the marker lands the text at the indent.
                TabStops = [new WordTabStop(item.LeftIndent ?? ListIndentPt, WordTabAlignment.Left)],
                LineSpacing = item.LineSpacing,
                LineSpacingRule = item.LineSpacingRule,
                // An empty item still stands at one line of the mark's face.
                EmptyLineFont = new FontSpec(
                    baseFormatting.FontName, false, false,
                    baseFormatting.FontSize ?? RunResolver.DefaultFontSizePt, 0),
            });

        return new ParagraphBlock
        {
            HeightPt = lines.Sum(line => line.Height),
            SpacingBeforePt = item.SpacingBefore ?? 0,
            SpacingAfterPt = item.SpacingAfter ?? 0,
            Lines = lines,
        };
    }

    /// <summary>
    /// The marker's own run. It takes the face the numbering level states when it
    /// states one — the Courier New circle at level one, say — and the item's own
    /// face otherwise, at the item's size either way.
    /// </summary>
    private static ResolvedRun MarkerRun(string marker, string? markerFont, FontSpec itemFont)
        => new ResolvedRun
        {
            Text = marker,
            Font = markerFont is null
                ? itemFont
                : new FontSpec(markerFont, false, false, itemFont.SizePt, 0),
        };

    /// <summary>
    /// A paragraph block carrying one run of inline text — the shape every
    /// not-a-paragraph element reduces to.
    /// </summary>
    private ParagraphBlock InlineBlock(string text, RunDecorations? decorations = null)
    {
        var run = new ResolvedRun
        {
            Text = text,
            Font = new FontSpec(null, false, false, RunResolver.DefaultFontSizePt, 0),
            Decorations = decorations ?? RunDecorations.None,
        };

        var lines = _lineLayout.LayOut(
            [run], new TextLayoutOptions { Width = _geometry.ContentWidth });

        return new ParagraphBlock
        {
            HeightPt = lines.Sum(line => line.Height),
            Lines = lines,
        };
    }

    /// <summary>
    /// The text a body field reduces to. Word fills fields on open and there is no
    /// field-update engine here, so the placeholder is what the reader gets — the
    /// same decision the QuestPDF path made; header and footer fields are the ones
    /// that resolve to real numbers.
    /// </summary>
    private static string FieldText(WordField field) => field.Kind switch
    {
        WordFieldKind.Page => "[PAGE]",
        WordFieldKind.NumPages => "[NUMPAGES]",
        WordFieldKind.Date => DateTime.UtcNow.ToString("yyyy-MM-dd"),
        WordFieldKind.Time => DateTime.UtcNow.ToString("HH:mm"),
        WordFieldKind.Author => "[AUTHOR]",
        WordFieldKind.Template => "[TEMPLATE]",
        WordFieldKind.Hyperlink => field.DisplayResult ?? "[HYPERLINK]",
        _ => $"[{field.Kind}]",
    };
}