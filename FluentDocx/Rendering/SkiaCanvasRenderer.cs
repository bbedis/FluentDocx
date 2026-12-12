using FluentDocx.Model;
using SkiaSharp;

namespace FluentDocx.Rendering;

/// <summary>
/// Draws composed pages onto an <see cref="SKCanvas"/>: the watermark behind everything,
/// the header and footer in their margin bands, then the body — paragraph lines with
/// their fragments' ink, rules, images. The same renderer feeds the PDF exporter and an
/// <see cref="SKSurface"/> preview, because the geometry was decided once, by the
/// layout, and a renderer that disagreed about where text goes could not change it.
/// </summary>
/// <remarks>
/// <para>
/// The canvas speaks points: a page is begun at the geometry's width and height, and
/// every placement is offset by the margins. Nothing here measures for wrapping — the
/// layout did that — but it does measure for alignment (a centred header, a centred
/// watermark) and for the per-glyph marginal advances every glyph is drawn at: the
/// text engine's shaped widths, one character at a time, so the ink and the geometry
/// agree to the glyph. The glyphs are drawn whole rather than through a shaped run —
/// the PDF backend does not round-trip a shaped run's text, and that cost is recorded
/// on <see cref="DrawTextShaped"/>.
/// </para>
/// <para>
/// Tables are task 3: a <see cref="TableBlock"/> draws nothing until
/// <c>TableLayout</c> gives it rows.
/// </para>
/// </remarks>
internal sealed class SkiaCanvasRenderer
{
    /// <summary>The size header and footer text is drawn at — the engine's default face.</summary>
    private const double ChromeFontSizePt = 12.0;

    /// <summary>
    /// How an image is sampled when it is drawn: linear filtering, no mipmaps — the
    /// overload the plain <c>DrawImage</c> kept winning deprecation warnings for.
    /// </summary>
    private static readonly SKSamplingOptions Sampling =
        new(SKFilterMode.Linear, SKMipmapMode.None);

    /// <summary>
    /// The grey a watermark is drawn in when the document does not state one — the
    /// colour the QuestPDF path used, kept so the two engines agree while both exist.
    /// </summary>
    private static readonly WordColor DefaultWatermarkColor = WordColor.FromRgb(192, 192, 192);

    private readonly SkiaTextMeasurer _measurer;
    private readonly SkiaFontResolver _resolver;
    private readonly PageRenderingContext _context;

    /// <summary>
    /// Creates a renderer that draws pages measured against <paramref name="context"/>'s
    /// geometry, with chrome and the total page count it carries.
    /// </summary>
    /// <param name="measurer">The text engine, for alignment measurements.</param>
    /// <param name="resolver">The font resolver, for the faces the text is drawn in.</param>
    /// <param name="context">The page box, watermark, header, footer and total pages.</param>
    /// <exception cref="ArgumentNullException">Any argument is null.</exception>
    public SkiaCanvasRenderer(
        SkiaTextMeasurer measurer, SkiaFontResolver resolver, PageRenderingContext context)
    {
        ArgumentNullException.ThrowIfNull(measurer);
        ArgumentNullException.ThrowIfNull(resolver);
        ArgumentNullException.ThrowIfNull(context);

        _measurer = measurer;
        _resolver = resolver;
        _context = context;
    }

    /// <summary>
    /// Draws one composed page: watermark, header, footer, then the body in flow order.
    /// </summary>
    /// <param name="canvas">The page's canvas, begun at the geometry's size.</param>
    /// <param name="page">The composed page to draw.</param>
    /// <exception cref="ArgumentNullException">Any argument is null.</exception>
    public void RenderPage(SKCanvas canvas, LaidPage page)
    {
        ArgumentNullException.ThrowIfNull(canvas);
        ArgumentNullException.ThrowIfNull(page);

        RenderWatermark(canvas);

        if (_context.Header is { } header)
            RenderChrome(canvas, header, isHeader: true, page.PageNumber);

        if (_context.Footer is { } footer)
            RenderChrome(canvas, footer, isHeader: false, page.PageNumber);

        foreach (var placement in page.Placements)
            RenderBlock(canvas, placement);
    }

    // --- Watermark ---

    /// <summary>
    /// Draws the watermark behind the content: centred on the page, turned 45°, in the
    /// colour and size the document states — the grey and 42 pt the model defaults to
    /// when it states nothing. Word's diagonal watermark is centred; the QuestPDF path
    /// parked it at 35% of the height, and the difference is recorded, not silent.
    /// </summary>
    private void RenderWatermark(SKCanvas canvas)
    {
        if (_context.Watermark is not { Text.Length: > 0 } watermark)
            return;

        var spec = new FontSpec(null, false, false, watermark.FontSize, 0);
        double width = _measurer.MeasureWidth(spec, watermark.Text);

        var typeface = _resolver.Resolve(spec);
        using var font = new SKFont(typeface, (float)watermark.FontSize);
        font.GetFontMetrics(out var metrics);

        using var paint = new SKPaint
        {
            Color = ToSKColor(watermark.Color ?? DefaultWatermarkColor),
            IsAntialias = true,
        };

        canvas.Save();
        canvas.Translate(
            (float)(_context.Geometry.WidthPt / 2),
            (float)(_context.Geometry.HeightPt / 2));
        canvas.RotateDegrees(45);

        // The baseline sits half a text-height below the centre, so the glyphs straddle
        // it rather than hanging above it. The text is drawn at its shaped marginal
        // positions — the width the centring counted is the width the ink lands at.
        DrawTextShaped(
            canvas, font, paint, spec, watermark.Text,
            -width / 2, -(metrics.Ascent + metrics.Descent) / 2);

        canvas.Restore();
    }

    // --- Header and footer ---

    /// <summary>
    /// Draws a header or footer at its fixed distance from the page edge — Word's
    /// header-from-edge, not centred in the margin band: the header's text top stands at
    /// the header distance, the footer's text bottom at the footer distance. The items
    /// resolve to text or to the page's number, aligned across the content box.
    /// </summary>
    private void RenderChrome(SKCanvas canvas, PageChrome chrome, bool isHeader, int pageNumber)
    {
        var text = string.Concat(chrome.Items.Select(item => item.Field switch
        {
            ChromeField.PageNumber => pageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture),
            ChromeField.TotalPages => _context.TotalPages.ToString(System.Globalization.CultureInfo.InvariantCulture),
            _ => item.Text,
        }));

        if (text.Length == 0)
            return;

        var spec = new FontSpec(null, false, false, ChromeFontSizePt, 0);
        double width = _measurer.MeasureWidth(spec, text);

        double x = chrome.Alignment switch
        {
            ChromeAlignment.Center =>
                _context.Geometry.MarginLeftPt + Math.Max(0, (_context.Geometry.ContentWidth - width) / 2),
            ChromeAlignment.Right =>
                _context.Geometry.MarginLeftPt + Math.Max(0, _context.Geometry.ContentWidth - width),
            _ => _context.Geometry.MarginLeftPt,
        };

        var typeface = _resolver.Resolve(spec);
        using var font = new SKFont(typeface, (float)ChromeFontSizePt);
        font.GetFontMetrics(out var metrics);

        // The fixed distance from the page edge the geometry states — Word's
        // header-from-edge, not centred in the margin band: the header's text top stands
        // at the header distance, the footer's text bottom at the footer distance. Skia
        // reports the ascent as a negative distance, so the header's baseline is the
        // distance minus it.
        double baseline = isHeader
            ? _context.Geometry.HeaderDistancePt - metrics.Ascent
            : _context.Geometry.HeightPt - _context.Geometry.FooterDistancePt - metrics.Descent;

        using var paint = new SKPaint { Color = SKColors.Black, IsAntialias = true };

        // Drawn at the shaped marginal positions: the alignment counted the shaped
        // width, so the ink lands where the geometry says.
        DrawTextShaped(canvas, font, paint, spec, text, x, baseline);
    }

    // --- Body blocks ---

    /// <summary>Draws one placed block.</summary>
    private void RenderBlock(SKCanvas canvas, PlacedBlock placement)
    {
        switch (placement.Block)
        {
            case ParagraphBlock paragraph:
                RenderParagraph(canvas, paragraph, placement);
                break;

            case RuleBlock rule:
                RenderRule(canvas, rule, placement.Y);
                break;

            case ImageBlock image:
                RenderImage(
                    canvas, image,
                    _context.Geometry.MarginLeftPt,
                    _context.Geometry.MarginTopPt + placement.Y);
                break;

            case TableBlock table:
                RenderTable(canvas, table, placement);
                break;

            // PageBreakBlock: the composer already ended the page; there is nothing here.
        }
    }

    /// <summary>
    /// Draws the lines of a paragraph that landed on this page, each fragment at its
    /// laid-out position and in its resolved ink.
    /// </summary>
    private void RenderParagraph(SKCanvas canvas, ParagraphBlock paragraph, PlacedBlock placement)
    {
        RenderParagraphBorders(canvas, paragraph, placement);

        double y = _context.Geometry.MarginTopPt + placement.Y;
        int last = Math.Min(placement.FirstLine + placement.LineCount, paragraph.Lines.Count);

        for (int index = placement.FirstLine; index < last; index++)
        {
            RenderLine(canvas, paragraph.Lines[index], _context.Geometry.MarginLeftPt, y);
            y += paragraph.Lines[index].Height;
        }
    }

    /// <summary>
    /// Draws a paragraph's own borders (<c>w:pBdr</c>): the box spans the text column
    /// less the paragraph's indents, each line held off the text by the side's
    /// <c>w:space</c> — Word draws a paragraph rule its own distance below the text
    /// (<c>w:space="1"</c> is the gap Word itself writes), so the near edge of every
    /// line sits that far outside the paragraph's box. A paragraph split across pages
    /// keeps its sides on every placement and its cap lines only on the placements that
    /// own them.
    /// </summary>
    private void RenderParagraphBorders(SKCanvas canvas, ParagraphBlock paragraph, PlacedBlock placement)
    {
        if (paragraph.Borders.Count == 0)
            return;

        var geometry = _context.Geometry;
        double top = geometry.MarginTopPt + placement.Y;
        double bottom = top + paragraph.HeightPt;
        double left = geometry.MarginLeftPt + paragraph.LeftIndentPt;
        double right = geometry.WidthPt - geometry.MarginRightPt - paragraph.RightIndentPt;
        bool startsHere = placement.FirstLine == 0;
        bool endsHere = placement.FirstLine + placement.LineCount >= paragraph.Lines.Count;

        foreach (var (side, border) in paragraph.Borders)
        {
            if (side == WordBorderSide.Top && !startsHere)
                continue;
            if (side == WordBorderSide.Bottom && !endsHere)
                continue;

            var cell = ToCellBorder(border);
            double space = border.SpacePt ?? 0;
            double half = BorderThickness(cell) / 2;

            switch (side)
            {
                case WordBorderSide.Top:
                    double topY = top - space - half;
                    RenderBorderLine(canvas, left, topY, right, topY, cell);
                    break;
                case WordBorderSide.Bottom:
                    double bottomY = bottom + space + half;
                    RenderBorderLine(canvas, left, bottomY, right, bottomY, cell);
                    break;
                case WordBorderSide.Left:
                    double leftX = left - space - half;
                    RenderBorderLine(canvas, leftX, top, leftX, bottom, cell);
                    break;
                case WordBorderSide.Right:
                    double rightX = right + space + half;
                    RenderBorderLine(canvas, rightX, top, rightX, bottom, cell);
                    break;
            }
        }
    }

    /// <summary>The model's resolved side border in the renderer's public-typed one.</summary>
    private static CellBorder ToCellBorder(SideBorder border) => new(border.Style, border.Color, border.WidthPt);

    /// <summary>Draws one laid-out line at <c>(x, y)</c>: every fragment in its ink.</summary>
    private void RenderLine(SKCanvas canvas, LaidLine line, double x, double y)
    {
        foreach (var fragment in line.Fragments)
        {
            RenderFragment(
                canvas, fragment,
                x + fragment.X,
                y + line.Baseline + fragment.Baseline);
        }
    }

    /// <summary>
    /// Draws the one table row this placement carries: its cells' shading, borders and
    /// content, the frame's edges this row owns, and the inside lines this row crosses.
    /// A row is the atomic unit a table breaks on, so a row drawn here is one the
    /// composer placed whole — or, when it is taller than the page, one placed anyway.
    /// </summary>
    private void RenderTable(SKCanvas canvas, TableBlock table, PlacedBlock placement)
    {
        var laid = table.Table;
        if (placement.FirstLine >= laid.Rows.Count)
            return;

        RenderLaidRow(
            canvas, laid, placement.FirstLine,
            _context.Geometry.MarginLeftPt + laid.TableX,
            _context.Geometry.MarginTopPt + placement.Y);
    }

    /// <summary>
    /// Draws one row of a laid-out table at <c>(tableX, rowY)</c>: each cell's shading,
    /// borders and content; the frame's top on the first row and bottom on the last, its
    /// sides on every row so a table split across pages keeps its frame; and the inside
    /// lines, suppressed where a merge or a column span crosses them.
    /// </summary>
    private void RenderLaidRow(SKCanvas canvas, LaidTable laid, int rowIndex, double tableX, double rowY)
    {
        if (rowIndex >= laid.Rows.Count)
            return;

        var row = laid.Rows[rowIndex];
        double tableWidth = laid.Width;
        bool isLastRow = rowIndex == laid.Rows.Count - 1;

        foreach (var cell in row.Cells)
        {
            if (cell.IsContinuation)
                continue; // a merge continuation draws no content and no borders

            double x = tableX + cell.X;

            if (cell.ShadeColor is { } shade)
            {
                using var fill = new SKPaint
                {
                    Color = ToSKColor(shade),
                    IsAntialias = false,
                    Style = SKPaintStyle.Fill,
                };
                canvas.DrawRect((float)x, (float)rowY, (float)cell.Width, (float)row.Height, fill);
            }

            RenderBorderLine(canvas, x, rowY, x + cell.Width, rowY, cell.Top);
            RenderBorderLine(canvas, x, rowY, x, rowY + row.Height, cell.Left);
            RenderBorderLine(canvas, x, rowY + row.Height, x + cell.Width, rowY + row.Height, cell.Bottom);
            RenderBorderLine(canvas, x + cell.Width, rowY, x + cell.Width, rowY + row.Height, cell.Right);

            RenderCellContent(canvas, cell, x + cell.ContentOffsetX, rowY + cell.ContentOffsetY);
        }

        // The frame: top on the first row, bottom on the last, sides on every row so a
        // table split across pages keeps its frame on each page it lands on.
        if (rowIndex == 0)
            RenderBorderLine(canvas, tableX, rowY, tableX + tableWidth, rowY, laid.Top);

        if (isLastRow)
            RenderBorderLine(canvas, tableX, rowY + row.Height, tableX + tableWidth, rowY + row.Height, laid.Bottom);

        RenderBorderLine(canvas, tableX, rowY, tableX, rowY + row.Height, laid.Left);
        RenderBorderLine(canvas, tableX + tableWidth, rowY, tableX + tableWidth, rowY + row.Height, laid.Right);

        // The inside horizontal line sits between rows, at the top of each row but the
        // first, segment by segment so a merge crossing it is not drawn through.
        if (rowIndex > 0 && laid.InsideHorizontal.Style != WordBorder.None)
        {
            foreach (var cell in row.Cells)
            {
                if (cell.IsContinuation)
                    continue;

                double x = tableX + cell.X;
                RenderBorderLine(canvas, x, rowY, x + cell.Width, rowY, laid.InsideHorizontal);
            }
        }

        // The inside vertical line sits at each column boundary within the row — a cell's
        // left edge past the table's own — and is suppressed where a merge continuation
        // sits at it. A spanned cell's inside boundaries are not cell edges, so they are
        // never drawn: the span covers them.
        if (laid.InsideVertical.Style != WordBorder.None)
        {
            foreach (var cell in row.Cells)
            {
                if (cell.X <= 0 || cell.IsContinuation)
                    continue;

                double x = tableX + cell.X;
                RenderBorderLine(canvas, x, rowY, x, rowY + row.Height, laid.InsideVertical);
            }
        }
    }

    /// <summary>
    /// Draws a cell's content blocks stacked from <c>(x, y)</c>: paragraph lines, images
    /// and — recursively — nested tables, each advancing the stack by its own height.
    /// </summary>
    private void RenderCellContent(SKCanvas canvas, LaidCell cell, double x, double y)
    {
        foreach (var block in cell.Content)
        {
            switch (block)
            {
                case ParagraphBlock paragraph:
                    foreach (var line in paragraph.Lines)
                    {
                        RenderLine(canvas, line, x, y);
                        y += line.Height;
                    }

                    break;

                case ImageBlock image:
                    RenderImage(canvas, image, x, y);
                    y += image.HeightPt;
                    break;

                case TableBlock nested:
                    for (int rowIndex = 0; rowIndex < nested.Table.Rows.Count; rowIndex++)
                    {
                        RenderLaidRow(canvas, nested.Table, rowIndex, x + nested.Table.TableX, y);
                        y += nested.Table.Rows[rowIndex].Height;
                    }

                    break;
            }
        }
    }

    /// <summary>
    /// The weight a side's line is drawn at: the weight the source states, or the style's
    /// default when it states none.
    /// </summary>
    private static double BorderThickness(CellBorder border)
        => border.WidthPt ?? (border.Style == WordBorder.Thick ? 1.5 : 0.5);

    /// <summary>
    /// Draws one border line at the weight and colour the two engines agree on — the
    /// QuestPDF path's mapping, kept so a border does not arrive at a different thickness
    /// in the two outputs. A dashed or dotted style gets a dash pattern; a double style
    /// gets a second line perpendicular to the first.
    /// </summary>
    private static void RenderBorderLine(
        SKCanvas canvas, double x1, double y1, double x2, double y2, CellBorder border)
    {
        if (border.Style == WordBorder.None)
            return;

        double thickness = BorderThickness(border);

        using var paint = new SKPaint
        {
            Color = ToSKColor(border.Color),
            IsAntialias = true,
            StrokeWidth = (float)thickness,
            Style = SKPaintStyle.Stroke,
        };

        if (border.Style is WordBorder.Dashed or WordBorder.Dotted)
        {
            paint.PathEffect = SKPathEffect.CreateDash(
                border.Style == WordBorder.Dotted ? [1f, 1f] : [2f, 1f], 0);
        }

        canvas.DrawLine((float)x1, (float)y1, (float)x2, (float)y2, paint);

        if (border.Style == WordBorder.Double)
        {
            bool horizontal = Math.Abs(y1 - y2) < 0.01;
            double dx = horizontal ? 0 : thickness * 2;
            double dy = horizontal ? thickness * 2 : 0;
            canvas.DrawLine((float)(x1 + dx), (float)(y1 + dy), (float)(x2 + dx), (float)(y2 + dy), paint);
        }
    }

    /// <summary>
    /// Draws one fragment: the highlight rect behind the glyphs when there is one, the
    /// glyphs themselves at their shaped marginal positions, then the underline and the
    /// strike at the positions the font metrics report.
    /// </summary>
    private void RenderFragment(SKCanvas canvas, TextFragment fragment, double x, double baselineY)
    {
        var spec = fragment.Font;
        var typeface = _resolver.Resolve(spec);

        using var font = new SKFont(typeface, (float)spec.SizePt);
        font.GetFontMetrics(out var metrics);
        double width = _measurer.MeasureWidth(spec, fragment.Text);

        if (fragment.Decorations.Highlight is { } highlight)
        {
            using var highlightPaint = new SKPaint
            {
                Color = ToSKColor(HighlightColor(highlight)),
                IsAntialias = false,
            };

            canvas.DrawRect(
                (float)x,
                (float)(baselineY + metrics.Ascent),
                (float)width,
                (float)(metrics.Descent - metrics.Ascent),
                highlightPaint);
        }

        using var paint = new SKPaint
        {
            Color = ToSKColor(fragment.Decorations.Color),
            IsAntialias = true,
        };

        // One glyph at a time, each placed at the marginal advance the layout
        // counted — the same marginals, through the same seam, so the ink and the
        // geometry agree to the glyph.
        DrawTextShaped(canvas, font, paint, spec, fragment.Text, x, baselineY);

        if (fragment.Decorations.Underline && fragment.Decorations.UnderlineStyle != WordUnderline.None)
            RenderUnderline(canvas, fragment, x, baselineY, metrics, width);

        if (fragment.Decorations.Strike)
            RenderStrike(canvas, fragment, x, baselineY, metrics, width);
    }

    /// <summary>
    /// Draws <paramref name="text"/> one glyph at a time, each at the marginal advance
    /// the layout counted: the seam's width of the text so far plus one character,
    /// minus the seam's width of the text so far. The marginals are the layout's own
    /// numbers through the same seam, so the ink lands exactly where the geometry
    /// says — kerning included, because the marginal of a kerned pair is narrower
    /// than either glyph's advance alone.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The glyphs are drawn whole, not through <c>DrawShapedText</c>: the PDF backend
    /// does not round-trip a shaped run's text — on the Carlito face a kerned pair
    /// extracts as a NUL and a ligature extracts as the ligature character, which
    /// would silently corrupt every kerned word of an exported document. Drawing the
    /// glyphs one at a time keeps the positions shaped and the text extractable; the
    /// ligature glyph is the recorded cost, the same family of cost as the tracking
    /// path's. A raster preview loses the ligature ink too, so the preview and the
    /// PDF agree.
    /// </para>
    /// </remarks>
    private void DrawTextShaped(
        SKCanvas canvas, SKFont font, SKPaint paint, FontSpec spec,
        string text, double x, double baselineY)
    {
        double penX = x;
        double previous = 0; // the seam's width of the text before this character
        string prefix = string.Empty;

        foreach (var character in text)
        {
            var value = character.ToString();
            canvas.DrawText(value, (float)penX, (float)baselineY, SKTextAlign.Left, font, paint);

            double ahead = _measurer.MeasureWidth(spec, prefix + value);
            penX += ahead - previous;
            previous = ahead;
            prefix += value;
        }
    }

    /// <summary>
    /// Draws the underline at the position the font metrics report, in the style the
    /// document states. The wave family has no path effect in SkiaSharp 4.x and is
    /// drawn as a single line — recorded, not silent; the dashed family shares one dash
    /// pattern rather than nine.
    /// </summary>
    private static void RenderUnderline(
        SKCanvas canvas, TextFragment fragment, double x, double baselineY,
        SKFontMetrics metrics, double width)
    {
        // SkiaSharp 4.x reports the decoration metrics as nullable — a font that does
        // not report one gets the honest fallback: a hairline at the baseline.
        double thickness = Math.Max(metrics.UnderlineThickness ?? 0, 0.5);
        double y = baselineY + (metrics.UnderlinePosition ?? 0);

        using var paint = new SKPaint
        {
            Color = ToSKColor(fragment.Decorations.Color),
            IsAntialias = true,
            StrokeWidth = (float)thickness,
            Style = SKPaintStyle.Stroke,
        };

        ApplyUnderlineEffect(paint, fragment.Decorations.UnderlineStyle, thickness);

        canvas.DrawLine((float)x, (float)y, (float)(x + width), (float)y, paint);

        if (fragment.Decorations.UnderlineStyle is WordUnderline.Double or WordUnderline.WavyDouble)
        {
            canvas.DrawLine(
                (float)x, (float)(y + thickness * 2),
                (float)(x + width), (float)(y + thickness * 2),
                paint);
        }
    }

    /// <summary>The dash patterns the underline styles map onto; the wave family maps to none.</summary>
    private static void ApplyUnderlineEffect(SKPaint paint, WordUnderline style, double thickness)
    {
        switch (style)
        {
            case WordUnderline.Dotted:
            case WordUnderline.DottedHeavy:
                paint.PathEffect = SKPathEffect.CreateDash(
                    [(float)(thickness * 0.5), (float)(thickness * 1.5)], 0);
                break;

            case WordUnderline.DashedHeavy:
            case WordUnderline.Dash:
            case WordUnderline.DashLong:
            case WordUnderline.DashLongHeavy:
            case WordUnderline.DotDash:
            case WordUnderline.DotDotDash:
            case WordUnderline.DashDotHeavy:
            case WordUnderline.DashDotDotHeavy:
                paint.PathEffect = SKPathEffect.CreateDash(
                    [(float)(thickness * 2), (float)thickness], 0);
                break;

            // Single, Words, Thick and the wave family: a plain line. The wave family
            // has no path effect in SkiaSharp 4.x — recorded, not silent.
            default:
                break;
        }
    }

    /// <summary>
    /// Draws the strike through the text at the position the font metrics report; a
    /// double strike draws two lines, the way <c>w:dstrike</c> means it.
    /// </summary>
    private static void RenderStrike(
        SKCanvas canvas, TextFragment fragment, double x, double baselineY,
        SKFontMetrics metrics, double width)
    {
        double thickness = Math.Max(metrics.StrikeoutThickness ?? 0, 0.5);
        double y = baselineY + (metrics.StrikeoutPosition ?? 0);

        using var paint = new SKPaint
        {
            Color = ToSKColor(fragment.Decorations.Color),
            IsAntialias = true,
            StrokeWidth = (float)thickness,
            Style = SKPaintStyle.Stroke,
        };

        canvas.DrawLine((float)x, (float)y, (float)(x + width), (float)y, paint);

        if (fragment.Decorations.DoubleStrike)
        {
            canvas.DrawLine(
                (float)x, (float)(y + thickness * 2),
                (float)(x + width), (float)(y + thickness * 2),
                paint);
        }
    }

    /// <summary>Draws a rule: a line at its own weight and colour, across the content box.</summary>
    private void RenderRule(SKCanvas canvas, RuleBlock rule, double y)
    {
        double lineY = _context.Geometry.MarginTopPt + y + rule.WeightPt / 2;

        using var paint = new SKPaint
        {
            Color = ToSKColor(rule.Color),
            IsAntialias = true,
            StrokeWidth = (float)rule.WeightPt,
            Style = SKPaintStyle.Stroke,
        };

        canvas.DrawLine(
            (float)_context.Geometry.MarginLeftPt, (float)lineY,
            (float)(_context.Geometry.MarginLeftPt + _context.Geometry.ContentWidth), (float)lineY,
            paint);
    }

    /// <summary>
    /// Draws an image at its resolved size and position, turned about its own centre when
    /// the element states a rotation. An undecodable image draws nothing — the block
    /// already laid out at zero, so the page keeps its place rather than losing the
    /// document.
    /// </summary>
    private void RenderImage(SKCanvas canvas, ImageBlock image, double x, double y)
    {
        using var skiaImage = SKImage.FromEncodedData(image.Image.Data);
        if (skiaImage is null)
            return;

        var destination = new SKRect(
            (float)x, (float)y,
            (float)(x + image.WidthPt), (float)(y + image.HeightPt));

        if (image.Image.RotationDeg != 0)
        {
            canvas.Save();
            canvas.Translate(destination.MidX, destination.MidY);
            canvas.RotateDegrees((float)image.Image.RotationDeg);
            canvas.Translate(-destination.MidX, -destination.MidY);
            canvas.DrawImage(skiaImage, destination, Sampling, null);
            canvas.Restore();
        }
        else
        {
            canvas.DrawImage(skiaImage, destination, Sampling, null);
        }
    }

    // --- Colour mapping ---

    /// <summary>The model's colour, or black when the document stated none.</summary>
    private static SKColor ToSKColor(WordColor? color) =>
        color is null ? SKColors.Black : new SKColor(color.R, color.G, color.B);

    /// <summary>
    /// Word's highlight palette: the colour each <see cref="WordHighlight"/> name means
    /// in Word, so a highlighted span is the same yellow in the PDF as in the .docx.
    /// </summary>
    private static WordColor HighlightColor(WordHighlight highlight) => highlight switch
    {
        WordHighlight.Black => WordColor.Black,
        WordHighlight.Blue => WordColor.Blue,
        WordHighlight.Cyan => WordColor.FromRgb(0, 255, 255),
        WordHighlight.DarkBlue => WordColor.FromRgb(0, 0, 128),
        WordHighlight.DarkCyan => WordColor.FromRgb(0, 128, 128),
        WordHighlight.DarkGreen => WordColor.FromRgb(0, 128, 0),
        WordHighlight.DarkMagenta => WordColor.FromRgb(128, 0, 128),
        WordHighlight.DarkRed => WordColor.FromRgb(128, 0, 0),
        WordHighlight.DarkYellow => WordColor.FromRgb(128, 128, 0),
        WordHighlight.Green => WordColor.FromRgb(0, 255, 0),
        WordHighlight.LightGray => WordColor.FromRgb(192, 192, 192),
        WordHighlight.Magenta => WordColor.FromRgb(255, 0, 255),
        WordHighlight.Red => WordColor.Red,
        WordHighlight.White => WordColor.White,
        WordHighlight.Yellow => WordColor.FromRgb(255, 255, 0),
        _ => WordColor.FromRgb(255, 255, 0),
    };
}