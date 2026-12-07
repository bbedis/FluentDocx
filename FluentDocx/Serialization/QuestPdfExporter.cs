using FluentDocx.Model;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;

namespace FluentDocx.Serialization;

/// <summary>
/// Default <see cref="IPdfExporter"/> backed by QuestPDF. It renders the in-memory
/// model to a PDF using QuestPDF's bundled Lato font (no OS font required, so the
/// export is independent of the host platform).
/// </summary>
public sealed class QuestPdfExporter : IPdfExporter
{
    /// <inheritdoc />
    public void Export(WordDocument doc, Stream target)
    {
        ArgumentNullException.ThrowIfNull(doc);
        ArgumentNullException.ThrowIfNull(target);
        var model = doc.Model;

        if (QuestPDF.Settings.License is null)
            QuestPDF.Settings.License = LicenseType.Community;
        QuestPDF.Settings.EnableDetailedLayoutErrors = true;

        // Gracefully fall back when a requested font isn't available — QuestPDF 2026.9+
        // throws by default on missing font families and missing glyphs, but we only
        // bundle Lato and must not depend on system fonts.
        QuestPDF.Settings.ThrowOnMissingFontFamilies = false;
        QuestPDF.Settings.ThrowOnMissingTextGlyphs = false;

        var docProps = model.Properties;
        var meta = new DocumentMetadata();
        if (!string.IsNullOrEmpty(docProps.Author))  meta.Author = docProps.Author!;
        if (!string.IsNullOrEmpty(docProps.Title))    meta.Title = docProps.Title!;
        if (!string.IsNullOrEmpty(docProps.Subject))  meta.Subject = docProps.Subject!;
        if (!string.IsNullOrEmpty(docProps.Keywords)) meta.Keywords = docProps.Keywords!;

        var pdf = Document.Create(container =>
        {
            container.Page(page =>
            {
                // Page orientation: A4 portrait (default) or landscape.
                var pageSize = model.PageOrientation == WordPageOrientation.Landscape
                    ? PageSizes.A4.Landscape()
                    : PageSizes.A4.Portrait();
                page.Size(pageSize);

                // Watermark: behind-content overlay, renders once per page.
                if (model.Watermark is { Text: not null and not "" } wm)
                {
                    var color = Color.FromRGB(wm.Color?.R ?? 192, wm.Color?.G ?? 192, wm.Color?.B ?? 192);
                    page.Background()
                        .Element(el => el
                            .AlignCenter()
                            .MinWidth(pageSize.Width)
                            .MinHeight(pageSize.Height)
                            .PaddingTop((float)(pageSize.Height * 0.35))
                            .Rotate(45)
                            .Text(wm.Text)
                            .FontSize((float)wm.FontSize)
                            .FontColor(color));
                }

                // Margins in QuestPDF default to inches. Use small enough margins so that
                // tables with wide column-width specs can fit on the page.
                page.Margin(1);

                page.DefaultTextStyle(style => style.FontFamily("Lato").FontSize(12));

                if (model.HeaderContent is not null)
                    RenderPageContent(page.Header(), model.HeaderContent);

                var visitor = new BodyVisitor();
                page.Content().Column(column =>
                {
                    foreach (var element in model.Elements)
                        element.Accept(visitor, new QuestPdfRenderTarget(column.Item()));
                });

                if (model.FooterContent is not null)
                    RenderPageContent(page.Footer(), model.FooterContent);
            });
        }).WithMetadata(meta);

        pdf.GeneratePdf(target);
    }

    #region Body visitor (replaces the former switch(element) loop)

    /// <summary>
    /// Renders each <see cref="WordElement"/> subtype via polymorphic dispatch.
    /// Adding a new element type only requires a new <c>Visit</c> overload — this class never changes.
    /// </summary>
    private sealed class BodyVisitor : IElementVisitor
    {
        // Auto-numbering for notes without an explicit ReferenceNumber.
        private int _footnoteCounter;
        private int _endnoteCounter;

        /// <summary>
        /// Recovers the layout container from the render target the model handed over.
        /// </summary>
        /// <remarks>
        /// The model names <see cref="Model.IRenderTarget"/> and nothing else, so the container
        /// comes back through a downcast. That cast lives here — in the layer that already
        /// references QuestPDF — rather than in the model, which is the point of the
        /// abstraction. The only target this exporter ever passes is a
        /// <see cref="QuestPdfRenderTarget"/>.
        /// </remarks>
        private static IContainer Container(IRenderTarget? target)
            => ((QuestPdfRenderTarget?)target)!.Container;

        public void Visit(WordParagraph paragraph, IRenderTarget? target)
            => RenderParagraph(Container(target), paragraph);

        public void Visit(WordTable table, IRenderTarget? target)
            => Container(target).Table(tbl => RenderTableBody(tbl, table));

        public void Visit(WordRule rule, IRenderTarget? target)
        {
            // A line, drawn at the rule's own weight and colour — not a bordered table,
            // which would inherit that table's geometry and padding.
            var color = rule.Color is WordColor ink
                ? Color.FromRGB(ink.R, ink.G, ink.B)
                : Color.FromRGB(0, 0, 0);

            Container(target)
                .LineHorizontal((float)rule.Weight, Unit.Point)
                .LineColor(color);
        }

        public void Visit(WordSection section, IRenderTarget? target)
            => ElementExtensions.PageBreak(Container(target));

        public void Visit(WordImage image, IRenderTarget? target)
        {
            var container = Container(target);
            var stream = new System.IO.MemoryStream(image.Data);

            // .Rotate() wraps content — chain it BEFORE .Image().
            if (image.RotationDeg != 0)
                container.Rotate((float)image.RotationDeg).Image(stream);
            else
                container.Image(stream);
        }

        public void Visit(WordHyperlink hyperlink, IRenderTarget? target)
            => ElementExtensions.Hyperlink(Container(target), hyperlink.Url).Text(hyperlink.Text);

        public void Visit(WordListItem listItem, IRenderTarget? target)
            => Container(target).Text($"{(listItem.IsNumbered ? "1. " : "• ")}{(listItem.Text ?? string.Empty)}");

        public void Visit(WordField field, IRenderTarget? target)
            => RenderField(Container(target), field);

        public void Visit(WordBookmark bookmark, IRenderTarget? target)
            => Container(target).Text(bookmark.Text ?? string.Empty);

        public void Visit(WordFootnote footnote, IRenderTarget? target)
        {
            // PDF has no page-bottom note area — render the marker and text inline.
            var number = footnote.ReferenceNumber > 0 ? footnote.ReferenceNumber : ++_footnoteCounter;
            Container(target).Text($"{number}. {footnote.Text ?? string.Empty}");
        }

        public void Visit(WordEndnote endnote, IRenderTarget? target)
        {
            var number = endnote.ReferenceNumber > 0 ? endnote.ReferenceNumber : ++_endnoteCounter;
            Container(target).Text($"{number}. {endnote.Text ?? string.Empty}");
        }

        public void Visit(WordComment comment, IRenderTarget? target)
        {
            // PDF has no margin annotation area, so the comment renders inline with
            // its attribution — enough to keep the information, if not the chrome.
            var author = string.IsNullOrWhiteSpace(comment.Author) ? null : $" — {comment.Author}";
            Container(target).Text($"[comment{author}] {comment.Text ?? string.Empty}");
        }

        public void Visit(WordContentControl control, IRenderTarget? target)
        {
            // PDF has no fillable-region chrome either; the tag and alias are kept as
            // an inline marker so the content is still identifiable.
            var label = string.IsNullOrWhiteSpace(control.Alias) ? control.Tag : $"{control.Tag} — {control.Alias}";
            Container(target).Text($"[{label}] {control.Text}");
        }

        public void Visit(WordTableOfContents toc, IRenderTarget? target)
        {
            // The entries are a Word field result; without a page-layout engine there is
            // nothing to compute here, so the placeholder is what the reader gets.
            Container(target).Text(toc.Placeholder ?? "Table of contents.");
        }

        public void Visit(WordRevision revision, IRenderTarget? target)
        {
            // PDF has no revision chrome, so the kind and author are kept as an inline
            // marker — enough to show the text was changed, if not to show how.
            var author = string.IsNullOrWhiteSpace(revision.Author) ? null : $" — {revision.Author}";
            var kind = revision.Kind == WordRevisionKind.Insertion ? "insertion" : "deletion";
            Container(target).Text($"[{kind}{author}] {revision.Text}");
        }
    }

    #endregion

    #region Field rendering

    private static void RenderField(IContainer container, WordField field)
    {
        var text = field.Kind switch
        {
            WordFieldKind.Page => "[PAGE]",
            WordFieldKind.NumPages => "[NUMPAGES]",
            WordFieldKind.Date => System.DateTime.UtcNow.ToString("yyyy-MM-dd"),
            WordFieldKind.Time => System.DateTime.UtcNow.ToString("HH:mm"),
            WordFieldKind.Author => "[AUTHOR]",
            WordFieldKind.Template => "[TEMPLATE]",
            WordFieldKind.Hyperlink => field.DisplayResult ?? "[HYPERLINK]",
            _ => $"[{field.Kind}]"
        };
        container.Text(text);
    }

    #endregion

    #region Rendering helpers (shared by visitor and direct calls)

    private static void RenderPageContent(IContainer slot, WordPageContent content)
    {
        IContainer aligned = content.Alignment switch
        {
            PageContentAlignment.Center => slot.AlignCenter(),
            PageContentAlignment.Right  => slot.AlignRight(),
            _                           => slot.AlignLeft(),
        };

        aligned.Text(text =>
        {
            foreach (var item in content.Items)
            {
                switch (item)
                {
                    case WordTextItem span: text.Span(span.Text); break;
                    case WordFieldItem field:
                        if (field.Kind == WordFieldKind.NumPages) text.TotalPages();
                        else text.CurrentPageNumber();
                        break;
                }
            }
        });
    }

    private static void RenderParagraph(IContainer container, WordParagraph p)
    {
        IContainer withSpacing = container;
        if (p.SpacingBefore.HasValue || p.SpacingAfter.HasValue)
        {
            double topIn = (float)((p.SpacingBefore ?? 0) / 72.0);
            double bottomIn = (float)((p.SpacingAfter ?? 0) / 72.0);
            withSpacing = container.PaddingTop((float)topIn, Unit.Inch)
                             .PaddingBottom((float)bottomIn, Unit.Inch);
        }

        var runs = p.Runs;
        if (runs.Count == 1)
        {
            var run = runs[0];
            switch (p.Alignment)
            {
                case WordAlignment.Center:
                    withSpacing.AlignCenter()
                        .DefaultTextStyle(style => ApplyRunProperties(style, run, p))
                        .Text(run.Text ?? string.Empty);
                    break;
                case WordAlignment.Right:
                    withSpacing.AlignRight()
                        .DefaultTextStyle(style => ApplyRunProperties(style, run, p))
                        .Text(run.Text ?? string.Empty);
                    break;
                default:
                    withSpacing.DefaultTextStyle(style => ApplyRunProperties(style, run, p))
                        .Text(run.Text ?? string.Empty);
                    break;
            }
        }
        else
        {
            // Multi-run paragraphs: render spans in a column, apply alignment at container level.
            IContainer aligner;
            switch (p.Alignment)
            {
                case WordAlignment.Center: aligner = withSpacing.AlignCenter()!; break;
                case WordAlignment.Right: aligner = withSpacing.AlignRight()!; break;
                default: aligner = withSpacing; break;
            }

            aligner!.Element(el => el.Column(col =>
            {
                foreach (var run in runs)
                    col.Item().DefaultTextStyle(style => ApplyRunProperties(style, run, p))
                        .Text(run.Text ?? string.Empty);
            }));
        }
    }

    /// <summary>
    /// Resolves the formatting for one run: the paragraph is the baseline and the run refines
    /// whatever it states.
    /// </summary>
    /// <remarks>
    /// This used to read only the run, never the paragraph — so a paragraph built as
    /// <c>new WordParagraph("…") { FontSize = 28 }</c> exported at the page default regardless
    /// of what was set. <c>WordRun.Bold</c>/<c>Italic</c> are nullable now, so "the run did not
    /// say" is a distinct value and the paragraph can supply the answer.
    /// </remarks>
    private static TextStyle ApplyRunProperties(TextStyle style, WordRun run, WordParagraph paragraph)
    {
        // A heading's weight and size come first; the paragraph and the run refine them.
        if (paragraph.HeadingLevel is int level)
            style = style.Bold().FontSize(HeadingFontSize(level));

        if ((run.Bold ?? paragraph.Bold) is true)
            style = style.Bold();

        if ((run.Italic ?? paragraph.Italic) is true)
            style = style.Italic();

        if ((run.FontSize ?? paragraph.FontSize) is double sizePt)
            style = style.FontSize((float)sizePt);

        var fontName = string.IsNullOrEmpty(run.FontName) ? paragraph.FontName : run.FontName;
        if (!string.IsNullOrEmpty(fontName))
            style = style.FontFamily(fontName);

        if ((run.Color ?? paragraph.Color) is WordColor color)
            style = style.FontColor(Color.FromRGB(color.R, color.G, color.B));

        return style;
    }

    private static float HeadingFontSize(int level) => Math.Max(12f, 22f - level);

    private static void RenderTableBody(TableDescriptor tbl, WordTable table)
    {
        var maxColumns = table.Rows.Count == 0 ? 1 : table.Rows.Max(r => r.Cells.Count);
        if (maxColumns < 1) maxColumns = 1;

        bool hasWidths = table.ColumnWidthValues.Count > 0 && table.ColumnWidthValues.Count == maxColumns;

        // If columns would be too wide for the page, fall back to relative sizing.
        double totalWidth = hasWidths ? table.ColumnWidthValues.Sum() : maxColumns * 300;
        bool useRelative = totalWidth > 540; // A4 page width minus 28pt margins on each side = 539pt

        tbl.ColumnsDefinition(cols =>
        {
            for (var i = 0; i < maxColumns; i++)
                if (useRelative || !hasWidths)
                    cols.RelativeColumn();
                else
                    cols.ConstantColumn((float)table.ColumnWidthValues[i], Unit.Point);
        });

        var rowIndex = 0;
        foreach (var row in table.Rows)
        {
            if (table.HasRepeatHeader && rowIndex == 0)
            {
                tbl.Header(header =>
                {
                    for (var c = 0; c < maxColumns; c++)
                    {
                        var cell = c < row.Cells.Count ? row.Cells[c] : null;
                        header.Cell()
                            .Padding(4)
                            .Text(cell?.Text ?? string.Empty);
                    }
                });
                rowIndex++;
                continue;
            }

            for (var c = 0; c < maxColumns; c++)
            {
                var cell = c < row.Cells.Count ? row.Cells[c] : null;

                // QuestPDF: chain directly into the table — local var discards the cell.
                IContainer cellContainer = tbl.Cell().Padding(4);

                // Per-cell shading: fill background color behind text.
                if (cell?.ShadeColor is { } shade)
                    cellContainer = cellContainer.Background(Color.FromRGB(shade.R, shade.G, shade.B));

                // Per-cell border, resolved side by side — a side with no line is left
                // undecorated rather than drawn like the rest.
                if (cell is not null)
                    cellContainer = ApplyCellBorder(cellContainer, cell);

                // Render nested elements if present, otherwise fall back to text.
                if (cell?.Elements.Count > 0)
                {
                    if (cell.Elements.Count == 1)
                    {
                        RenderNestedInCell(cellContainer, cell.Elements[0]);
                    }
                    else
                    {
                        // Multiple nested elements: use a column to stack them.
                        cellContainer.Column(col =>
                        {
                            foreach (var nested in cell.Elements)
                                RenderNestedInCell(col.Item()!, nested);
                        });
                    }
                }
                else
                {
                    cellContainer.Text(cell?.Text ?? string.Empty);
                }
            }

            rowIndex++;
        }
    }

    /// <summary>The four sides of a cell, in the order <c>CT_TcBorders</c> names them.</summary>
    private static readonly WordBorderSide[] CellSides =
    [
        WordBorderSide.Top,
        WordBorderSide.Left,
        WordBorderSide.Bottom,
        WordBorderSide.Right,
    ];

    /// <summary>
    /// The line weight a border is drawn at, in points — the same weight the <c>.docx</c>
    /// path uses, so a border does not arrive at a different thickness in the two outputs.
    /// </summary>
    private static float BorderPoints(WordBorder style) => style switch
    {
        WordBorder.None => 0f,
        WordBorder.Thick => 1.5f,
        _ => 0.5f,
    };

    /// <summary>
    /// Applies a cell's borders to its container, side by side.
    /// </summary>
    /// <remarks>
    /// <para>
    /// A side with no line is left undecorated. It used to draw the same border on all four
    /// whenever <c>CellBorder</c> was set, so a cell carrying a rule on one side arrived
    /// boxed.
    /// </para>
    /// <para>
    /// QuestPDF decorates a cell with one border colour, so a cell whose sides ask for
    /// different colours gets the first one it has. That is a limit of the box decoration,
    /// not of the model.
    /// </para>
    /// </remarks>
    private static IContainer ApplyCellBorder(IContainer cell, WordCell model)
    {
        var decorated = cell;
        var drawn = false;

        foreach (var side in CellSides)
        {
            var border = model.ResolveBorder(side);
            if (border.Style == WordBorder.None)
                continue;

            var thickness = BorderPoints(border.Style);
            decorated = side switch
            {
                WordBorderSide.Top => decorated.BorderTop(thickness),
                WordBorderSide.Left => decorated.BorderLeft(thickness),
                WordBorderSide.Bottom => decorated.BorderBottom(thickness),
                _ => decorated.BorderRight(thickness),
            };

            drawn = true;
        }

        if (!drawn)
            return decorated;

        var ink = CellSides
            .Select(model.ResolveBorder)
            .FirstOrDefault(border => border.Color is not null)
            .Color;

        return ink is WordColor colour
            ? decorated.BorderColor(Color.FromRGB(colour.R, colour.G, colour.B))
            : decorated;
    }

    private static void RenderNestedInCell(IContainer container, WordElement element)
    {
        switch (element)
        {
            case WordParagraph p:
                if (p.Runs.Count == 1)
                {
                    var run = p.Runs[0];
                    var style = ApplyRunProperties(new TextStyle(), run, p);
                    IContainer cell = container;
                    if (p.Alignment == WordAlignment.Center)
                        cell = cell.AlignCenter();
                    else if (p.Alignment == WordAlignment.Right)
                        cell = cell.AlignRight();
                    cell.DefaultTextStyle(style).Text(run.Text);
                }
                else
                {
                    // Multi-run: render each run in a column item.
                    IContainer aligner = container;
                    if (p.Alignment == WordAlignment.Center)
                        aligner = aligner.AlignCenter();
                    else if (p.Alignment == WordAlignment.Right)
                        aligner = aligner.AlignRight();
                    aligner.Element(el => el.Column(col =>
                    {
                        foreach (var run in p.Runs)
                        {
                            var style = ApplyRunProperties(new TextStyle(), run, p);
                            col.Item().DefaultTextStyle(style).Text(run.Text);
                        }
                    }));
                }
                break;
            case WordImage img:
                var stream = new System.IO.MemoryStream(img.Data);
                if (img.RotationDeg != 0)
                    container.Rotate((float)img.RotationDeg).Image(stream);
                else
                    container.Image(stream);
                break;
            case WordTable t:
                container.Table(tbl => RenderTableBody(tbl, t));
                break;
            case WordHyperlink h:
                container.Hyperlink(h.Url).Text(h.Text);
                break;
        }
    }

    #endregion
}
