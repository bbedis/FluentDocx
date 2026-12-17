using System.Text;
using FluentDocx.Model;

namespace FluentDocx.Operations;

/// <summary>
/// Converts the in-memory document model to an HTML5 document (v7 Phase F).
/// Walks the model through the same visitor contract the serializers use — no new
/// dependency, no package: HTML is text the model already knows how to describe.
/// </summary>
/// <remarks>
/// <para>
/// The mapping follows the PDF exporter's philosophy: keep the information, drop the
/// chrome. Semantic HTML carries what the model states — headings, paragraphs, tables,
/// lists, rules, links, images, run emphasis — and the elements with no HTML page
/// equivalent render as inline markers, the same way <c>QuestPdfExporter</c> renders them
/// (comments, revisions, content controls, footnotes). What is dropped is documented on
/// <c>WordDocument.ToHtml</c>.
/// </para>
/// </remarks>
internal static class HtmlConverter
{
    /// <summary>Converts the model to a complete, standalone HTML5 document.</summary>
    public static string Convert(DocumentModel model)
    {
        ArgumentNullException.ThrowIfNull(model);

        var sb = new StringBuilder();
        sb.Append("<!DOCTYPE html>\n<html>\n<head>\n<meta charset=\"utf-8\" />\n");

        var props = model.Properties;
        if (!string.IsNullOrEmpty(props.Title))
            sb.Append("<title>").Append(Escape(props.Title)).AppendLine("</title>");
        if (!string.IsNullOrEmpty(props.Author))
            sb.Append("<meta name=\"author\" content=\"").Append(Escape(props.Author)).AppendLine("\" />");
        if (!string.IsNullOrEmpty(props.Keywords))
            sb.Append("<meta name=\"keywords\" content=\"").Append(Escape(props.Keywords)).AppendLine("\" />");

        sb.AppendLine("</head>\n<body>");

        var visitor = new BodyVisitor(sb);
        if (model.HeaderContent is { } header)
        {
            sb.Append("<header");
            AppendAlignment(sb, header);
            sb.Append('>');
            visitor.AppendPageContent(header);
            sb.AppendLine("</header>");
        }

        foreach (var element in model.Elements)
            element.Accept(visitor, null);

        visitor.CloseList();
        if (model.FooterContent is { } footer)
        {
            sb.Append("<footer");
            AppendAlignment(sb, footer);
            sb.Append('>');
            visitor.AppendPageContent(footer);
            sb.AppendLine("</footer>");
        }

        sb.AppendLine("</body>\n</html>");
        return sb.ToString();
    }

    private static void AppendAlignment(StringBuilder sb, WordPageContent content)
    {
        var align = content.Alignment switch
        {
            PageContentAlignment.Left => "left",
            PageContentAlignment.Center => "center",
            PageContentAlignment.Right => "right",
            _ => null,
        };
        if (align is not null)
            sb.Append(" style=\"text-align:").Append(align).Append('"');
    }

    private static string Escape(string? text) => string.IsNullOrEmpty(text)
        ? string.Empty
        : text.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");

    /// <summary>The visitor that writes HTML into the document's StringBuilder.</summary>
    private sealed class BodyVisitor(StringBuilder sb) : IElementVisitor
    {
        /// <summary>The list element currently open, if any — <c>ul</c> or <c>ol</c>.</summary>
        private string? _openList;

        /// <summary>Footnote and endnote numbering, for notes that carry no number of their own.</summary>
        private int _footnoteCounter;
        private int _endnoteCounter;

        public void Visit(WordParagraph paragraph, IRenderTarget? target)
        {
            CloseList();
            var tag = paragraph.HeadingLevel is { } level ? $"h{Math.Clamp(level, 1, 6)}" : "p";
            sb.Append('<').Append(tag);
            if (paragraph.Alignment is { } alignment && tag == "p")
                sb.Append(" style=\"text-align:").Append(CssAlignment(alignment)).Append('"');
            sb.Append('>');

            AppendInlineContent(paragraph);
            sb.AppendLine($"</{tag}>");
        }

        /// <summary>
        /// Runs when present — each carries its own formatting; the paragraph's own
        /// properties are the fallback for runs that state none, and the only source
        /// when the paragraph has no runs at all (which is what a loaded document has).
        /// </summary>
        private void AppendInlineContent(WordParagraph paragraph)
        {
            var runs = paragraph.Runs;
            if (runs.Count == 0)
            {
                sb.Append(ApplyParagraphFormat(Escape(paragraph.Text), paragraph));
                return;
            }

            foreach (var run in runs)
                sb.Append(RunHtml(run, paragraph));
        }

        /// <summary>Wraps text in the paragraph's own emphasis — the no-runs path.</summary>
        private static string ApplyParagraphFormat(string text, WordParagraph paragraph)
        {
            if (text.Length == 0)
                return text;
            if (paragraph.Bold) text = $"<strong>{text}</strong>";
            if (paragraph.Italic) text = $"<em>{text}</em>";
            if (paragraph.Underline) text = $"<u>{text}</u>";
            if (paragraph.Strike) text = $"<del>{text}</del>";
            if (paragraph.Highlight is { } highlight)
                text = $"<mark data-highlight=\"{highlight}\">{text}</mark>";
            if (paragraph.Color is { } color)
                text = $"<span style=\"color:#{color.Hex}\">{text}</span>";
            return text;
        }

        private static string RunHtml(WordRun run, WordParagraph paragraph)
        {
            var text = Escape(run.Text);
            if (text.Length == 0)
                return string.Empty;

            // Effective formatting: the run states it, or the paragraph does.
            if (run.Bold ?? paragraph.Bold) text = $"<strong>{text}</strong>";
            if (run.Italic ?? paragraph.Italic) text = $"<em>{text}</em>";
            if ((run.Underline ?? paragraph.Underline) == true) text = $"<u>{text}</u>";
            if ((run.Strike ?? paragraph.Strike) == true) text = $"<del>{text}</del>";
            if ((run.Highlight ?? paragraph.Highlight) is { } highlight)
                text = $"<mark data-highlight=\"{highlight}\">{text}</mark>";

            var color = run.Color ?? paragraph.Color;
            if (color is not null)
                text = $"<span style=\"color:#{color.Hex}\">{text}</span>";

            return text;
        }

        public void Visit(WordTable table, IRenderTarget? target)
        {
            CloseList();
            sb.AppendLine("<table>");
            foreach (var row in table.Rows)
            {
                sb.AppendLine("<tr>");
                foreach (var cell in row.Cells)
                {
                    sb.Append("<td");
                    if (cell.ColSpan > 1)
                        sb.Append(" colspan=\"").Append(cell.ColSpan).Append('"');
                    if (cell.RowSpan > 1)
                        sb.Append(" rowspan=\"").Append(cell.RowSpan).Append('"');
                    if (cell.ShadeColor is { } shade)
                        sb.Append(" style=\"background-color:#").Append(shade.Hex).Append('"');
                    sb.Append('>');
                    sb.Append(Escape(cell.Text));
                    sb.AppendLine("</td>");
                }
                sb.AppendLine("</tr>");
            }
            sb.AppendLine("</table>");
        }

        public void Visit(WordRule rule, IRenderTarget? target)
        {
            CloseList();
            sb.AppendLine("<hr />");
        }

        public void Visit(WordSection section, IRenderTarget? target)
        {
            CloseList();
            sb.AppendLine("<div style=\"page-break-before:always\"></div>");
        }

        public void Visit(WordImage image, IRenderTarget? target)
        {
            CloseList();
            var mime = MimeType(image.Format);
            sb.Append("<img alt=\"\" src=\"data:").Append(mime).Append(";base64,")
              .Append(System.Convert.ToBase64String(image.Data)).Append('"');
            if (image.WidthPt is { } width)
                sb.Append(" width=\"").Append(PtToPx(width)).Append('"');
            if (image.HeightPt is { } height)
                sb.Append(" height=\"").Append(PtToPx(height)).Append('"');
            sb.AppendLine(" />");
        }

        public void Visit(WordHyperlink hyperlink, IRenderTarget? target)
        {
            CloseList();
            if (!ImportMapping.IsSafeScheme(hyperlink.Url))
            {
                // javascript: / data: / vbscript: hrefs execute in the browser;
                // render the text without the anchor instead.
                sb.AppendLine(Escape(hyperlink.Text));
                return;
            }
            sb.Append("<a href=\"").Append(Escape(hyperlink.Url)).Append("\">")
              .Append(Escape(hyperlink.Text)).AppendLine("</a>");
        }

        public void Visit(WordListItem listItem, IRenderTarget? target)
        {
            var tag = listItem.IsNumbered ? "ol" : "ul";
            if (_openList != tag)
            {
                CloseList();
                _openList = tag;
                sb.AppendLine($"<{tag}>");
            }
            sb.Append("<li>").Append(Escape(listItem.Text)).AppendLine("</li>");
        }

        /// <summary>Closes the open list, if one is open. Called between element kinds and at the end.</summary>
        public void CloseList()
        {
            if (_openList is null)
                return;
            sb.AppendLine($"</{_openList}>");
            _openList = null;
        }

        public void Visit(WordField field, IRenderTarget? target)
        {
            CloseList();
            sb.Append(Escape(FieldText.Of(field))).AppendLine();
        }

        public void Visit(WordBookmark bookmark, IRenderTarget? target)
        {
            CloseList();
            sb.Append(Escape(bookmark.Text)).AppendLine();
        }

        public void Visit(WordFootnote footnote, IRenderTarget? target)
        {
            CloseList();
            // HTML has no page-bottom note area either — same inline rendering as the PDF.
            var number = footnote.ReferenceNumber > 0 ? footnote.ReferenceNumber : ++_footnoteCounter;
            sb.Append(Escape($"{number}. {footnote.Text}")).AppendLine();
        }

        public void Visit(WordEndnote endnote, IRenderTarget? target)
        {
            CloseList();
            var number = endnote.ReferenceNumber > 0 ? endnote.ReferenceNumber : ++_endnoteCounter;
            sb.Append(Escape($"{number}. {endnote.Text}")).AppendLine();
        }

        public void Visit(WordComment comment, IRenderTarget? target)
        {
            CloseList();
            var author = string.IsNullOrWhiteSpace(comment.Author) ? null : $" — {comment.Author}";
            sb.Append(Escape($"[comment{author}] {comment.Text}")).AppendLine();
        }

        public void Visit(WordContentControl control, IRenderTarget? target)
        {
            CloseList();
            var label = string.IsNullOrWhiteSpace(control.Alias) ? control.Tag : $"{control.Tag} — {control.Alias}";
            sb.Append(Escape($"[{label}] {control.Text}")).AppendLine();
        }

        public void Visit(WordTableOfContents toc, IRenderTarget? target)
        {
            CloseList();
            sb.Append(Escape(toc.Placeholder ?? "Table of contents.")).AppendLine();
        }

        public void Visit(WordRevision revision, IRenderTarget? target)
        {
            CloseList();
            var author = string.IsNullOrWhiteSpace(revision.Author) ? null : $" — {revision.Author}";
            var kind = revision.Kind == WordRevisionKind.Insertion ? "insertion" : "deletion";
            sb.Append(Escape($"[{kind}{author}] {revision.Text}")).AppendLine();
        }

        /// <summary>Header/footer items: text is text, fields are their placeholder.</summary>
        public void AppendPageContent(WordPageContent content)
        {
            foreach (var item in content.Items)
            {
                switch (item)
                {
                    case WordTextItem text:
                        sb.Append(Escape(text.Text));
                        break;
                    case WordFieldItem field:
                        sb.Append(Escape(FieldText.Placeholder(field.Kind)));
                        break;
                }
            }
            sb.AppendLine();
        }
    }

    private static string CssAlignment(WordAlignment alignment) => alignment switch
    {
        WordAlignment.Left => "left",
        WordAlignment.Center => "center",
        WordAlignment.Right => "right",
        WordAlignment.Justify => "justify",
        _ => "left",
    };

    private static string MimeType(string format) => format.ToLowerInvariant() switch
    {
        "png" => "image/png",
        "jpeg" or "jpg" => "image/jpeg",
        "gif" => "image/gif",
        "bmp" => "image/bmp",
        "tiff" or "tif" => "image/tiff",
        "emf" => "image/emf",
        "wmf" => "image/wmf",
        "svg" => "image/svg+xml",
        _ => $"image/{format.ToLowerInvariant()}",
    };

    /// <summary>Points to pixels at 96 dpi — the CSS reference pixel.</summary>
    private static int PtToPx(double points) => (int)Math.Round(points * 96.0 / 72.0);
}