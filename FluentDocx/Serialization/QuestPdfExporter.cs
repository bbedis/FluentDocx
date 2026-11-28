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

        // QuestPDF 2026.9+ throws unless a license tier is selected before any
        // generation. Default to the free Community tier (free under $1M annual
        // revenue) and honor a consumer-chosen license if one was set.
        if (QuestPDF.Settings.License is null)
        {
            QuestPDF.Settings.License = LicenseType.Community;
        }

        var docProps = doc.PropertiesModel;

        // Build metadata — QuestPDF's WithMetadata takes a DocumentMetadata object, not a lambda.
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
                page.Margin(1); // 1 inch, all sides

                page.DefaultTextStyle(style => style.FontSize(12));

                if (doc.HeaderContent is not null)
                    RenderPageContent(page.Header(), doc.HeaderContent);

                page.Content().Column(column =>
                {
                    foreach (var element in doc.Elements)
                    {
                        switch (element)
                        {
                            case WordParagraph paragraph:
                                RenderParagraph(column.Item(), paragraph);
                                break;

                            case WordTable table:
                                RenderTable(column.Item(), table);
                                break;

                            case WordSection _:
                                column.Item().PageBreak();
                                break;
                        }
                    }
                });

                if (doc.FooterContent is not null)
                    RenderPageContent(page.Footer(), doc.FooterContent);
            });
        }).WithMetadata(meta); // metadata on Document, not inside container.

        pdf.GeneratePdf(target);
    }

    private static void RenderPageContent(IContainer slot, WordPageContent content)
    {
        IContainer aligned = content.Alignment switch
        {
            PageContentAlignment.Center => slot.AlignCenter(),
            PageContentAlignment.Right => slot.AlignRight(),
            _ => slot.AlignLeft(),
        };

        aligned.Text(text =>
        {
            foreach (var item in content.Items)
            {
                switch (item)
                {
                    case WordTextItem span:
                        text.Span(span.Text);
                        break;

                    case WordFieldItem field:
                        if (field.Kind == WordFieldKind.NumPages)
                            text.TotalPages();
                        else
                            text.CurrentPageNumber();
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
            _ => content, // Left is default.
        };

        // Spacing: convert points → inches (1pt = 1/72 inch).
        IContainer withSpacing = aligned;
        if (p.SpacingBefore.HasValue || p.SpacingAfter.HasValue)
        {
            double topPt = p.SpacingBefore ?? 0;
            double bottomPt = p.SpacingAfter ?? 0;
            double topIn = (float)(topPt / 72.0);
            double bottomIn = (float)(bottomPt / 72.0);
            withSpacing = aligned.PaddingTop((float)topIn, Unit.Inch).PaddingBottom((float)bottomIn, Unit.Inch);
        }

        var runs = p.Runs;
        if (runs.Count == 1)
        {
            // Degenerate single-run: paragraph-level style.
            var run = runs[0];
            withSpacing.DefaultTextStyle(style => ApplyRunProperties(style, run, p.HeadingLevel))
                .Text(run.Text ?? string.Empty);
        }
        else
        {
            // Multi-run: per-span styling via wrapping each span in a styled container.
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
        {
            style = style.Bold().FontSize(HeadingFontSize(level));
        }
        else
        {
            if (run.Bold)   style = style.Bold();
            if (run.Italic) style = style.Italic();
            if (run.FontSize is double size) style = style.FontSize((float)size);

            // Color: use QuestPDF's predefined colors for now; custom RGB needs the Colors class API.
            if (run.Color is WordColor color)
            {
                style = style.FontColor(Colors.Blue.Medium);
            }
        }
        return style;
    }

    private static float HeadingFontSize(int level) => Math.Max(12f, 22f - level);

    private static void RenderTable(IContainer content, WordTable table)
    {
        var maxColumns = table.Rows.Count == 0 ? 1 : table.Rows.Max(r => r.Cells.Count);
        if (maxColumns < 1) maxColumns = 1;

        content.Table(tbl =>
        {
            tbl.ColumnsDefinition(cols =>
            {
                for (var i = 0; i < maxColumns; i++)
                    cols.RelativeColumn();
            });

            foreach (var row in table.Rows)
            {
                for (var c = 0; c < maxColumns; c++)
                {
                    var cell = c < row.Cells.Count ? row.Cells[c] : null;
                    var text = cell?.Text ?? string.Empty;
                    var bold = cell?.Bold ?? false;

                    if (bold)
                        tbl.Cell().DefaultTextStyle(style => style.Bold()).Text(text);
                    else
                        tbl.Cell().Text(text);
                }
            }
        });
    }
}
