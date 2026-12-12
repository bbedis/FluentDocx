using FluentDocx.Model;
using SkiaSharp;

namespace FluentDocx.Rendering;

/// <summary>
/// A border as the table layout resolved it: the style, the colour and the weight — the
/// three things the renderer needs. Mirrors the model's internal <c>SideBorder</c> in
/// public types so the laid-out table carries nothing internal across the seam.
/// </summary>
/// <param name="Style">The line's style; <see cref="WordBorder.None"/> draws nothing.</param>
/// <param name="Color">The line's colour, or null for black.</param>
/// <param name="WidthPt">The line weight in points from <c>w:sz</c>, or null when the
/// source states none — the renderer falls back to the style's default weight.</param>
internal readonly record struct CellBorder(WordBorder Style, WordColor? Color, double? WidthPt = null);

/// <summary>
/// One laid-out cell: where it sits in the table, how tall it is, what it carries and
/// how it is framed. A merge continuation carries no content and no borders — the
/// anchor's frame covers the merged region, the way Word draws it.
/// </summary>
internal sealed class LaidCell
{
    /// <summary>The cell's left edge, in points from the table's left.</summary>
    public double X { get; init; }

    /// <summary>The cell's width in points — the spanned columns' combined width.</summary>
    public double Width { get; init; }

    /// <summary>The cell's height in points: the row's height, borders and shading span it.</summary>
    public double Height { get; init; }

    /// <summary>How many grid columns the cell spans.</summary>
    public int ColSpan { get; init; } = 1;

    /// <summary>How many grid rows the cell spans; 1 is no merge.</summary>
    public int RowSpan { get; init; } = 1;

    /// <summary>Whether this is a vertical-merge continuation: no content, no borders.</summary>
    public bool IsContinuation { get; init; }

    /// <summary>The fill behind the cell's content, or null for none.</summary>
    public WordColor? ShadeColor { get; init; }

    /// <summary>The cell's content blocks, stacked from the inset the margins and the vertical alignment decide.</summary>
    public IReadOnlyList<LayoutBlock> Content { get; init; } = [];

    /// <summary>Where the content starts horizontally within the cell: the left margin.</summary>
    public double ContentOffsetX { get; init; }

    /// <summary>Where the content starts vertically within the cell: the top margin plus the alignment's offset.</summary>
    public double ContentOffsetY { get; init; }

    /// <summary>The four sides, resolved: a side the cell named wins, else none.</summary>
    public CellBorder Top { get; init; }

    /// <summary>The left side, resolved.</summary>
    public CellBorder Left { get; init; }

    /// <summary>The bottom side, resolved.</summary>
    public CellBorder Bottom { get; init; }

    /// <summary>The right side, resolved.</summary>
    public CellBorder Right { get; init; }
}

/// <summary>One laid-out row: its height and its cells, in grid order.</summary>
internal sealed class LaidRow
{
    /// <summary>The row's height in points — the atomic page-break unit.</summary>
    public double Height { get; init; }

    /// <summary>The row's cells, continuations included.</summary>
    public IReadOnlyList<LaidCell> Cells { get; init; } = [];
}

/// <summary>
/// A laid-out table: the column grid, the rows, the frame and the alignment. The
/// composer flows its rows; the renderer draws them. Nothing here names a page — a row
/// is the unit the page breaks on, and the table's own width and position are decided
/// here so the renderer only has to place them.
/// </summary>
internal sealed class LaidTable
{
    /// <summary>The table's width in points: the column grid's combined width.</summary>
    public double Width { get; init; }

    /// <summary>Where the table sits in the content box, the alignment's doing.</summary>
    public double TableX { get; init; }

    /// <summary>The rows, in document order.</summary>
    public IReadOnlyList<LaidRow> Rows { get; init; } = [];

    /// <summary>Whether the first row reprints on every continuation page.</summary>
    public bool HasRepeatHeader { get; init; }

    /// <summary>The frame's four sides, from the table's own borders.</summary>
    public CellBorder Top { get; init; }

    /// <summary>The frame's left side.</summary>
    public CellBorder Left { get; init; }

    /// <summary>The frame's bottom side.</summary>
    public CellBorder Bottom { get; init; }

    /// <summary>The frame's right side.</summary>
    public CellBorder Right { get; init; }

    /// <summary>The line between rows, or a style of none when the table states no inside line.</summary>
    public CellBorder InsideHorizontal { get; init; }

    /// <summary>The line between columns, or a style of none.</summary>
    public CellBorder InsideVertical { get; init; }
}

/// <summary>
/// Lays a table out: the column grid, the rows as break units, the cell geometry, the
/// merges, the frame and the nested content. Word's table algorithm, bounded honestly —
/// a fixed grid from the stated widths when the table states exactly as many as the grid
/// has columns, an autofit from the content otherwise (the widest unbreakable span per
/// column, bounded by the content box), rows atomic unless taller than a page (which is
/// placed anyway, the way Word places content it cannot break), and a vertical merge
/// whose anchor is laid out once over the merged rows' combined height.
/// </summary>
/// <remarks>
/// <para>
/// The cell content is laid out through the same seams the body uses: a paragraph is
/// resolved and wrapped by <see cref="TextLineLayout"/>, an image is decoded for its
/// intrinsic size, a nested table is laid out recursively. An element the QuestPDF path
/// did not render inside a cell is skipped here too, so the two engines agree on what a
/// cell carries.
/// </para>
/// </remarks>
internal sealed class TableLayout
{
    /// <summary>
    /// Word's default cell margin: 5.4 pt left and right, none top and bottom — the
    /// <c>tblCellMar</c> the OOXML spec defaults to, so a table whose margins were never
    /// stated is framed the way Word frames one.
    /// </summary>
    private const double DefaultMarginLeftPt = 5.4;
    private const double DefaultMarginRightPt = 5.4;

    /// <summary>The blue a hyperlink is drawn in inside a cell — Word's link colour.</summary>
    private static readonly RunDecorations LinkDecorations = new(
        WordColor.FromRgb(0x05, 0x63, 0xC1), true, WordUnderline.Single, false, false, null);

    private readonly ITextMeasurer _measurer;
    private readonly TextLineLayout _lineLayout;
    private readonly IReadOnlyDictionary<string, WordStyle> _styles;

    /// <summary>
    /// Creates a table layout that measures text through <paramref name="measurer"/> and
    /// resolves cell styles from <paramref name="styles"/>.
    /// </summary>
    /// <param name="measurer">The text engine to measure against.</param>
    /// <param name="styles">The registered styles, keyed by name.</param>
    /// <exception cref="ArgumentNullException">Any argument is null.</exception>
    public TableLayout(ITextMeasurer measurer, IReadOnlyDictionary<string, WordStyle> styles)
    {
        ArgumentNullException.ThrowIfNull(measurer);
        ArgumentNullException.ThrowIfNull(styles);

        _measurer = measurer;
        _lineLayout = new TextLineLayout(measurer);
        _styles = styles;
    }

    /// <summary>
    /// Lays <paramref name="table"/> out into the width the content box offers.
    /// </summary>
    /// <param name="table">The table to lay out.</param>
    /// <param name="contentWidth">The width available, in points.</param>
    /// <returns>The laid-out table.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="table"/> is null.</exception>
    public LaidTable LayOut(WordTable table, double contentWidth)
    {
        ArgumentNullException.ThrowIfNull(table);

        var widths = ColumnWidths(table, contentWidth);
        double tableWidth = widths.Sum();

        var offsets = new double[widths.Length + 1];
        for (int column = 1; column < offsets.Length; column++)
            offsets[column] = offsets[column - 1] + widths[column - 1];

        double tableX = table.Alignment switch
        {
            WordTableAlignment.Center => Math.Max(0, (contentWidth - tableWidth) / 2),
            WordTableAlignment.Right => Math.Max(0, contentWidth - tableWidth),
            _ => 0,
        };

        var margins = ResolveMargins(table);
        var rows = new List<LaidRow>();
        var mergeRemaining = new int[widths.Length];
        var mergeSpan = new int[widths.Length];

        foreach (var row in table.Rows)
            rows.Add(LayOutRow(row, offsets, widths, mergeRemaining, mergeSpan, margins));

        return new LaidTable
        {
            Width = tableWidth,
            TableX = tableX,
            Rows = rows,
            HasRepeatHeader = table.HasRepeatHeader,
            Top = Frame(table, WordBorderSide.Top),
            Left = Frame(table, WordBorderSide.Left),
            Bottom = Frame(table, WordBorderSide.Bottom),
            Right = Frame(table, WordBorderSide.Right),
            InsideHorizontal = Frame(table, WordBorderSide.InsideHorizontal),
            InsideVertical = Frame(table, WordBorderSide.InsideVertical),
        };
    }

    /// <summary>
    /// The column grid: the stated widths when the table states exactly as many as the
    /// grid has columns, an autofit from the content otherwise. Whatever the grid
    /// resolves to, a grid wider than the content box is scaled down column by column
    /// rather than hanging over the margin — the page shows what the text column shows.
    /// </summary>
    private double[] ColumnWidths(WordTable table, double contentWidth)
    {
        int columns = table.Rows.Count == 0
            ? 1
            : table.Rows.Max(row => row.Cells.Sum(cell => Math.Max(1, cell.ColSpan)));

        columns = Math.Max(1, columns);

        var stated = table.ColumnWidthValues;
        double[] widths = stated.Count == columns
            ? [.. stated]
            : AutoFitWidths(table, columns);

        double total = widths.Sum();
        if (total > contentWidth && contentWidth > 0)
        {
            double scale = contentWidth / total;
            return [.. widths.Select(width => width * scale)];
        }

        return widths;
    }

    /// <summary>
    /// Word sizes a column from its content when the grid states no complete widths:
    /// the widest unbreakable span — the longest word's advance, an image's stated
    /// width — in every cell that sits in the column, plus the cell margins. A merged
    /// cell's span divides equally across the columns it covers, the simplification
    /// this engine bounds; a column no content touches stands at its margins alone,
    /// the way Word's collapsed empty column does.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The column is sized for the word to fit exactly, and a float subtraction can
    /// leave the content an ulp short of it — the word the column was sized for would
    /// wrap. A billionth of a point of slack guarantees the fit; it is invisible at
    /// any zoom and changes no geometry a reader could see.
    /// </para>
    /// </remarks>
    private double[] AutoFitWidths(WordTable table, int columns)
    {
        var margins = ResolveMargins(table);
        var widths = new double[columns];

        foreach (var row in table.Rows)
        {
            int column = 0;
            foreach (var cell in row.Cells)
            {
                int span = Math.Max(1, cell.ColSpan);
                double perColumn =
                    (WidestUnbreakableSpan(cell) + margins.Left + margins.Right + AutofitSlackPt) / span;

                for (int covered = column; covered < Math.Min(columns, column + span); covered++)
                    widths[covered] = Math.Max(widths[covered], perColumn);

                column += span;
            }
        }

        return widths;
    }

    /// <summary>
    /// The hair of slack an autofit column carries over the span it was sized for, so
    /// the float subtraction of the margins can never leave the content an ulp short
    /// and wrap the word the column exists to hold.
    /// </summary>
    private const double AutofitSlackPt = 1e-9;

    /// <summary>
    /// The widest unbreakable span a cell's content states: the longest word's advance
    /// in its paragraphs' runs and hyperlinks, or an image's stated width. A nested
    /// table states none here — its own autofit runs when the cell lays it out.
    /// </summary>
    private double WidestUnbreakableSpan(WordCell cell)
    {
        double widest = 0;

        if (cell.Elements.Count > 0)
        {
            foreach (var element in cell.Elements)
            {
                switch (element)
                {
                    case WordParagraph paragraph:
                        widest = Math.Max(widest, WidestRunWord(paragraph));
                        break;
                    case WordHyperlink hyperlink:
                        widest = Math.Max(
                            widest,
                            WidestWord(
                                new FontSpec(null, false, false, RunResolver.DefaultFontSizePt, 0),
                                hyperlink.Text));
                        break;
                    case WordImage image:
                        widest = Math.Max(widest, image.WidthPt ?? 0);
                        break;
                    // A rule, a note, a comment inside a cell: the QuestPDF path did not
                    // render them there either, and neither does this one.
                }
            }
        }
        else if (!string.IsNullOrEmpty(cell.Text))
        {
            // The legacy text as the cell's own paragraph, resolved the way the cell
            // lays it out — the autofit measures the face the content stands in.
            var paragraph = new WordParagraph(cell.Text)
            {
                Bold = cell.Bold,
                FontSize = cell.FontSize,
                Color = cell.Color,
            };

            widest = WidestRunWord(paragraph);
        }

        return widest;
    }

    /// <summary>The widest word's advance across the paragraph's resolved runs.</summary>
    private double WidestRunWord(WordParagraph paragraph)
    {
        var baseFormatting = RunResolver.ResolveBase(paragraph, _styles);
        double widest = 0;

        foreach (var run in paragraph.Runs)
        {
            var resolved = RunResolver.Resolve(run, paragraph, baseFormatting);
            widest = Math.Max(widest, WidestWord(resolved.Font, resolved.Text));
        }

        return widest;
    }

    /// <summary>
    /// The advance of the longest word in <paramref name="text"/>: a word the line
    /// cannot break is what a column must hold whole. Spaces, tabs and line breaks
    /// are the word boundaries, the ones the wrap rule breaks at.
    /// </summary>
    private double WidestWord(FontSpec font, string? text)
    {
        if (string.IsNullOrEmpty(text))
            return 0;

        double widest = 0;
        foreach (var word in text.Split([' ', '\t', '\n'], StringSplitOptions.RemoveEmptyEntries))
            widest = Math.Max(widest, _measurer.MeasureWidth(font, word));

        return widest;
    }

    /// <summary>The cell margins: the table's when it states them, Word's defaults otherwise.</summary>
    private static (double Top, double Bottom, double Left, double Right) ResolveMargins(WordTable table)
    {
        var margins = table.CellMargins;
        return (
            margins?.Top ?? 0,
            margins?.Bottom ?? 0,
            margins?.Left ?? DefaultMarginLeftPt,
            margins?.Right ?? DefaultMarginRightPt);
    }

    /// <summary>The table's own border on one side, or a style of none.</summary>
    private static CellBorder Frame(WordTable table, WordBorderSide side) =>
        table.BorderSides.TryGetValue(side, out var border)
            ? new CellBorder(border.Style, border.Color, border.WidthPt)
            : default;

    /// <summary>The model's resolved side border in the renderer's public-typed one.</summary>
    private static CellBorder ToCellBorder(SideBorder border) => new(border.Style, border.Color, border.WidthPt);

    /// <summary>
    /// Lays one row out in two passes: the merge walk places continuations where an
    /// anchor above still reaches and the row's own cells flow into the columns the merges
    /// do not cover; the row's height is the tallest cell's, never less than the row
    /// states; then each cell is materialised at that height with its content offset by
    /// the margins and the vertical alignment.
    /// </summary>
    private LaidRow LayOutRow(
        WordRow row, double[] offsets, double[] widths,
        int[] mergeRemaining, int[] mergeSpan,
        (double Top, double Bottom, double Left, double Right) margins)
    {
        int columns = widths.Length;
        var drafts = new List<CellDraft>();
        var continued = new List<int>();
        int column = 0;
        int cellIndex = 0;

        while (column < columns)
        {
            if (mergeRemaining[column] > 0)
            {
                int span = Math.Max(1, mergeSpan[column]);
                drafts.Add(new CellDraft(
                    X: offsets[column],
                    Width: SpanWidth(offsets, column, span),
                    ColSpan: span,
                    RowSpan: mergeRemaining[column],
                    IsContinuation: true));
                continued.Add(column);
                column += span;
                continue;
            }

            if (cellIndex >= row.Cells.Count)
                break; // the row ran out of cells: the rest of the grid is empty

            var cell = row.Cells[cellIndex];
            int colSpan = Math.Max(1, cell.ColSpan);
            double cellWidth = SpanWidth(offsets, column, colSpan);
            double contentWidth = Math.Max(0, cellWidth - margins.Left - margins.Right);
            var content = LayOutCellContent(cell, contentWidth);

            drafts.Add(new CellDraft(
                X: offsets[column],
                Width: cellWidth,
                ColSpan: colSpan,
                RowSpan: Math.Max(1, cell.RowSpan),
                IsContinuation: false,
                ShadeColor: cell.ShadeColor,
                Content: content,
                // Word's row height carries the cell paragraphs' spacing with their
                // lines: a cell whose paragraph states space before and after stands
                // taller by it, the same spacing the body paragraphs stand by.
                ContentHeight: content.Sum(block => block.SpacingBeforePt + block.HeightPt + block.SpacingAfterPt),
                VerticalAlignment: cell.VerticalAlignment,
                Top: ToCellBorder(cell.ResolveBorder(WordBorderSide.Top)),
                Left: ToCellBorder(cell.ResolveBorder(WordBorderSide.Left)),
                Bottom: ToCellBorder(cell.ResolveBorder(WordBorderSide.Bottom)),
                Right: ToCellBorder(cell.ResolveBorder(WordBorderSide.Right))));

            if (cell.RowSpan > 1)
            {
                for (int covered = column; covered < Math.Min(columns, column + colSpan); covered++)
                {
                    mergeRemaining[covered] = cell.RowSpan - 1;
                    mergeSpan[covered] = colSpan;
                }
            }

            column += colSpan;
            cellIndex++;
        }

        double height = 0;
        foreach (var draft in drafts)
        {
            if (!draft.IsContinuation)
                height = Math.Max(height, draft.ContentHeight + margins.Top + margins.Bottom);
        }

        height = Math.Max(height, row.RowHeight ?? 0);

        var cells = drafts.Select(draft => new LaidCell
        {
            X = draft.X,
            Width = draft.Width,
            Height = height,
            ColSpan = draft.ColSpan,
            RowSpan = draft.RowSpan,
            IsContinuation = draft.IsContinuation,
            ShadeColor = draft.IsContinuation ? null : draft.ShadeColor,
            Content = draft.IsContinuation ? [] : draft.Content ?? [],
            ContentOffsetX = draft.IsContinuation ? 0 : margins.Left,
            ContentOffsetY = draft.IsContinuation ? 0 : ContentOffsetY(draft, height, margins),
            Top = draft.IsContinuation ? default : draft.Top,
            Left = draft.IsContinuation ? default : draft.Left,
            Bottom = draft.IsContinuation ? default : draft.Bottom,
            Right = draft.IsContinuation ? default : draft.Right,
        }).ToList();

        foreach (var continuedColumn in continued)
        {
            if (mergeRemaining[continuedColumn] > 0)
                mergeRemaining[continuedColumn]--;
        }

        return new LaidRow { Height = height, Cells = cells };
    }

    /// <summary>
    /// Where a cell's content starts vertically: the top margin, plus the vertical
    /// alignment's offset inside the space the margins leave.
    /// </summary>
    private static double ContentOffsetY(
        CellDraft draft, double rowHeight,
        (double Top, double Bottom, double Left, double Right) margins)
    {
        double available = rowHeight - margins.Top - margins.Bottom;
        double offset = draft.VerticalAlignment switch
        {
            WordVerticalAlignment.Center => Math.Max(0, (available - draft.ContentHeight) / 2),
            WordVerticalAlignment.Bottom => Math.Max(0, available - draft.ContentHeight),
            _ => 0, // Top, and the null that means Top
        };

        return margins.Top + offset;
    }

    /// <summary>The combined width of <paramref name="span"/> columns starting at <paramref name="column"/>.</summary>
    private static double SpanWidth(double[] offsets, int column, int span) =>
        offsets[Math.Min(offsets.Length - 1, column + span)] - offsets[column];

    /// <summary>
    /// Lays a cell's content out: the nested elements when it carries them, else the
    /// legacy text as a single paragraph in the cell's own formatting. An element the
    /// QuestPDF path did not render inside a cell is skipped, so the two agree.
    /// </summary>
    private IReadOnlyList<LayoutBlock> LayOutCellContent(WordCell cell, double contentWidth)
    {
        var blocks = new List<LayoutBlock>();

        if (cell.Elements.Count > 0)
        {
            foreach (var element in cell.Elements)
            {
                switch (element)
                {
                    case WordParagraph paragraph:
                        blocks.Add(LayOutParagraph(paragraph, contentWidth));
                        break;
                    case WordImage image:
                        blocks.Add(LayOutImage(image));
                        break;
                    case WordTable nested:
                        blocks.Add(LayOutNestedTable(nested, contentWidth));
                        break;
                    case WordHyperlink hyperlink:
                        blocks.Add(InlineBlock(hyperlink.Text, contentWidth, LinkDecorations));
                        break;
                    // A rule, a note, a comment inside a cell: the QuestPDF path did not
                    // render them there either, and neither does this one.
                }
            }

            return blocks;
        }

        if (!string.IsNullOrEmpty(cell.Text))
        {
            var paragraph = new WordParagraph(cell.Text)
            {
                Bold = cell.Bold,
                FontSize = cell.FontSize,
                Color = cell.Color,
            };
            blocks.Add(LayOutParagraph(paragraph, contentWidth));
        }

        return blocks;
    }

    /// <summary>Lays a nested table out recursively at the cell's content width.</summary>
    private TableBlock LayOutNestedTable(WordTable nested, double contentWidth)
    {
        var laid = LayOut(nested, contentWidth);
        return new TableBlock
        {
            HeightPt = laid.Rows.Sum(row => row.Height),
            Table = laid,
        };
    }

    /// <summary>Resolves and wraps one paragraph at the cell's content width.</summary>
    private ParagraphBlock LayOutParagraph(WordParagraph paragraph, double contentWidth)
    {
        var baseFormatting = RunResolver.ResolveBase(paragraph, _styles);

        var runs = new List<ResolvedRun>(paragraph.Runs.Count);
        foreach (var run in paragraph.Runs)
            runs.Add(RunResolver.Resolve(run, paragraph, baseFormatting));

        var lines = _lineLayout.LayOut(
            runs,
            new TextLayoutOptions
            {
                Width = contentWidth,
                LeftIndent = paragraph.LeftIndent ?? 0,
                RightIndent = paragraph.RightIndent ?? 0,
                FirstLineIndent = paragraph.FirstLineIndent
                    ?? (paragraph.HangingIndent is double hanging ? -hanging : null),
                Alignment = paragraph.Alignment ?? baseFormatting.Alignment ?? WordAlignment.Left,
                LineSpacing = paragraph.LineSpacing,
                LineSpacingRule = paragraph.LineSpacingRule,
                TabStops = paragraph.TabStops.ToList(),
                // An empty cell paragraph still stands at one line of the mark's face:
                // the face w:pPr/w:rPr states when it states one, the paragraph's own
                // face otherwise.
                EmptyLineFont = new FontSpec(
                    paragraph.MarkFontName ?? baseFormatting.FontName,
                    baseFormatting.Bold, baseFormatting.Italic,
                    paragraph.MarkFontSizePt ?? baseFormatting.FontSize
                        ?? RunResolver.DefaultFontSizePt, 0),
            });

        return new ParagraphBlock
        {
            HeightPt = lines.Sum(line => line.Height),
            SpacingBeforePt = paragraph.SpacingBefore ?? 0,
            SpacingAfterPt = paragraph.SpacingAfter ?? 0,
            Lines = lines,
        };
    }

    /// <summary>
    /// Resolves an image's size: the element's stated width and height, else the
    /// intrinsic size decoded from the bytes, scaled to the cell's width when it is wider
    /// than the cell — the way Word scales an oversized inline image to the column. An
    /// undecodable image is zero, as in the body.
    /// </summary>
    private ImageBlock LayOutImage(WordImage image)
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
                    (image.WidthPt is double stated ? intrinsicHeight * (stated / intrinsicWidth) : intrinsicHeight);
            }
        }

        return new ImageBlock { Image = image, WidthPt = width, HeightPt = height };
    }

    /// <summary>A paragraph block carrying one run of inline text at the cell's width.</summary>
    private ParagraphBlock InlineBlock(string text, double contentWidth, RunDecorations decorations)
    {
        var run = new ResolvedRun
        {
            Text = text,
            Font = new FontSpec(null, false, false, RunResolver.DefaultFontSizePt, 0),
            Decorations = decorations,
        };

        var lines = _lineLayout.LayOut(
            [run], new TextLayoutOptions { Width = contentWidth });

        return new ParagraphBlock { HeightPt = lines.Sum(line => line.Height), Lines = lines };
    }

    /// <summary>
    /// A cell before its row's height is known: what the walk collected, waiting to be
    /// materialised at the height the tallest cell decides.
    /// </summary>
    /// <param name="X">The cell's left edge.</param>
    /// <param name="Width">The cell's width.</param>
    /// <param name="ColSpan">The columns it spans.</param>
    /// <param name="RowSpan">The rows it spans.</param>
    /// <param name="IsContinuation">Whether it is a merge continuation.</param>
    /// <param name="ShadeColor">The fill, or null.</param>
    /// <param name="Content">The laid-out content blocks.</param>
    /// <param name="ContentHeight">The content's combined height.</param>
    /// <param name="VerticalAlignment">Where the content sits, or null for top.</param>
    /// <param name="Top">The resolved top side.</param>
    /// <param name="Left">The resolved left side.</param>
    /// <param name="Bottom">The resolved bottom side.</param>
    /// <param name="Right">The resolved right side.</param>
    private readonly record struct CellDraft(
        double X, double Width, int ColSpan, int RowSpan, bool IsContinuation,
        WordColor? ShadeColor = null,
        IReadOnlyList<LayoutBlock>? Content = null,
        double ContentHeight = 0,
        WordVerticalAlignment? VerticalAlignment = null,
        CellBorder Top = default,
        CellBorder Left = default,
        CellBorder Bottom = default,
        CellBorder Right = default);
}