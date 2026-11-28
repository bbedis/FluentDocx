using FluentDocx.Model;
using QuestPDF;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;

namespace FluentDocx.Serialization;

/// <summary>
/// Default <see cref="IPdfExporter"/> backed by QuestPDF. It renders the in-memory
/// model to a PDF using QuestPDF's bundled Lato font (no OS font required, so the
/// export is independent of the host platform). PDF output in v1 covers paragraphs,
/// headings and tables.
/// </summary>
public sealed class QuestPdfExporter : IPdfExporter
{
    /// <inheritdoc />
    public void Export(WordDocument doc, Stream target)
    {
        ArgumentNullException.ThrowIfNull(doc);
        ArgumentNullException.ThrowIfNull(target);

        if (QuestPDF.Settings.License is null)
            QuestPDF.Settings.License = LicenseType.Community;

        var docProps = doc.PropertiesModel;
        var meta = new DocumentMetadata();
        if (!string.IsNullOrEmpty(docProps.Author))  meta.Author = docProps.Author!;
        if (!string.IsNullOrEmpty(docProps.Title))    meta.Title = docProps.Title!;
        if (!string.IsNullOrEmpty(docProps.Subject))  meta.Subject = docProps.Subject!;
        if (!string.IsNullOrEmpty(docProps.Keywords)) meta.Keywords = docProps.Keywords!;

        var pdf = Document.Create(container =>
        {
            container.Page(page =>
            {
                page.Size(PageSizes.A4);
                page.Margin(1);
                page.DefaultTextStyle(style => style.FontSize(12));

                if (doc.HeaderContent is not null)
                    RenderPageContent(page.Header(), doc.HeaderContent);

                page.Content().Column(column =>
                {
                    foreach (var element in doc.Elements)
                    {
                        switch (element)
                        {
                            case WordParagraph p:   RenderParagraph(column.Item(), p); break;
                            case WordTable t:       RenderTable(column.Item(), t);     break;
                            case WordSection _:     column.Item().PageBreak();         break;
                        }
                    }
                });

                if (doc.FooterContent is not null)
                    RenderPageContent(page.Footer(), doc.FooterContent);
            });
        }).WithMetadata(meta);

        pdf.GeneratePdf(target);
    }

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

    private static void RenderParagraph(IContainer content, WordParagraph p)
    {
        IContainer aligned = p.Alignment switch
        {
            WordAlignment.Center => content.AlignCenter(),
            WordAlignment.Right  => content.AlignRight(),
            _                    => content,
        };

        IContainer withSpacing = aligned;
        if (p.SpacingBefore.HasValue || p.SpacingAfter.HasValue)
        {
            double topIn = (float)((p.SpacingBefore ?? 0) / 72.0);
            double bottomIn = (float)((p.SpacingAfter ?? 0) / 72.0);
            withSpacing = aligned.PaddingTop((float)topIn, Unit.Inch)
                             .PaddingBottom((float)bottomIn, Unit.Inch);
        }

        var runs = p.Runs;
        if (runs.Count == 1)
        {
            var run = runs[0];
            withSpacing.DefaultTextStyle(style => ApplyRunProperties(style, run, p.HeadingLevel))
                .Text(run.Text ?? string.Empty);
        }
        else
        {
            withSpacing.Element(el => el.Column(col =>
            {
                foreach (var run in runs)
                {
                    col.Item().DefaultTextStyle(style => ApplyRunProperties(style, run, null))
                        .Text(run.Text ?? string.Empty);
                }
            }));
        }
    }

    private static TextStyle ApplyRunProperties(TextStyle style, WordRun run, int? headingLevel)
    {
        if (headingLevel is int level)
            return style.Bold().FontSize(HeadingFontSize(level));

        if (run.Bold)   style = style.Bold();
        if (run.Italic) style = style.Italic();
        if (run.FontSize is double size) style = style.FontSize((float)size);
        // Color: use QuestPDF's named color palette.
        if (run.Color is WordColor color)
            style = style.FontColor(Colors.Blue.Medium); // placeholder — custom RGB needs more work.

        return style;
    }

    private static float HeadingFontSize(int level) => Math.Max(12f, 22f - level);

    private static void RenderTable(IContainer content, WordTable table)
    {
        var maxColumns = table.Rows.Count == 0 ? 1 : table.Rows.Max(r => r.Cells.Count);
        if (maxColumns < 1) maxColumns = 1;

        bool hasWidths = table.ColumnWidthValues.Count > 0 && table.ColumnWidthValues.Count == maxColumns;

        content.Table(tbl =>
        {
            tbl.ColumnsDefinition(cols =>
            {
                for (var i = 0; i < maxColumns; i++)
                    if (hasWidths) cols.ConstantColumn((float)table.ColumnWidthValues[i], Unit.Point);
                    else           cols.RelativeColumn();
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
                                  .DefaultTextStyle(s => s.Bold())
                                  .Text(cell?.Text ?? string.Empty);
                        }
                    });
                    rowIndex++;
                    continue;
                }

                for (var c = 0; c < maxColumns; c++)
                {
                    var cell = c < row.Cells.Count ? row.Cells[c] : null;
                    var text = cell?.Text ?? string.Empty;
                    var bold = cell?.Bold ?? false;

                    var cellEl = tbl.Cell();
                    if (cell != null && cell.ColSpan > 1) cellEl.ColumnSpan((uint)cell.ColSpan);

                    IContainer cCont = cellEl;
                    if (bold) cCont.DefaultTextStyle(s => s.Bold());
                    cCont.Text(text);
                }

                rowIndex++;
            }
        });
    }
}
