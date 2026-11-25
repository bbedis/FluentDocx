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

        var pdf = Document.Create(container =>
        {
            container.Page(page =>
            {
                page.Size(PageSizes.A4);
                page.Margin(1); // 1 inch, all sides
                page.DefaultTextStyle(style => style.FontSize(12));

                // Headers/footers are document-global in the model; QuestPDF's page.Header()/
                // page.Footer() slots repeat on every page (and may each be defined only once,
                // which matches the single-value model). Slots are defined header, content, footer.
                if (doc.HeaderContent is not null)
                {
                    RenderPageContent(page.Header(), doc.HeaderContent);
                }

                // The content slot is a vertical stack; a Column lays the elements out in order.
                // The Column handler yields a ColumnDescriptor; each child is placed on a
                // fresh IContainer via Item() (ColumnDescriptor itself is not an IContainer).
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
                                // Start a new section on a new page: push subsequent content
                                // onto a fresh page.
                                column.Item().PageBreak();
                                break;
                        }
                    }
                });

                if (doc.FooterContent is not null)
                {
                    RenderPageContent(page.Footer(), doc.FooterContent);
                }
            });
        });

        pdf.GeneratePdf(target);
    }

    // Renders a header/footer slot: apply the per-slot alignment, then a single Text whose
    // spans are the content's text items and whose page-number fields map to QuestPDF's
    // CurrentPageNumber()/TotalPages() (both inside the Text descriptor).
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
                        {
                            text.TotalPages();
                        }
                        else
                        {
                            text.CurrentPageNumber();
                        }

                        break;
                }
            }
        });
    }

    private static void RenderParagraph(IContainer content, WordParagraph p)
    {
        // QuestPDF's modern API styles text via DefaultTextStyle(Func<TextStyle,TextStyle>)
        // (the Text(string, Action<TextStyle>) overload no longer exists). The model stores a
        // double for font size (to match Open XML's FontSize ctor); QuestPDF takes a float, so we
        // cast at this boundary — the values are exact in float, no precision is lost.
        content.DefaultTextStyle(style =>
        {
            if (p.HeadingLevel is int level)
            {
                style = style.Bold().FontSize(HeadingFontSize(level));
            }
            else
            {
                if (p.Bold)
                {
                    style = style.Bold();
                }

                if (p.Italic)
                {
                    style = style.Italic();
                }

                if (p.FontSize is double size)
                {
                    style = style.FontSize((float)size);
                }
            }

            return style;
        }).Text(p.Text ?? string.Empty);
    }

    private static float HeadingFontSize(int level)
    {
        // 1 → largest, 9 → smallest; never below the body size. Returns float to
        // match QuestPDF's TextStyle.FontSize(float) signature.
        return Math.Max(12f, 22f - level);
    }

    private static void RenderTable(IContainer content, WordTable table)
    {
        var maxColumns = table.Rows.Count == 0 ? 1 : table.Rows.Max(r => r.Cells.Count);
        if (maxColumns < 1)
        {
            maxColumns = 1; // QuestPDF requires at least one column.
        }

        content.Table(tbl =>
        {
            tbl.ColumnsDefinition(cols =>
            {
                for (var i = 0; i < maxColumns; i++)
                {
                    cols.RelativeColumn();
                }
            });

            foreach (var row in table.Rows)
            {
                for (var c = 0; c < maxColumns; c++)
                {
                    var cell = c < row.Cells.Count ? row.Cells[c] : null;
                    var text = cell?.Text ?? string.Empty;
                    var bold = cell?.Bold ?? false;

                    var cellContainer = tbl.Cell();
                    if (bold)
                    {
                        cellContainer.DefaultTextStyle(style => style.Bold()).Text(text);
                    }
                    else
                    {
                        cellContainer.Text(text);
                    }
                }
            }
        });
    }
}
