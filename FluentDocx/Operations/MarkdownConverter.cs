using System.Text;
using FluentDocx.Model;

namespace FluentDocx.Operations;

/// <summary>
/// Converts the in-memory document model to Markdown (v7 Phase F). The same walk as
/// <see cref="HtmlConverter"/> — the same visitor contract, no new dependency — emitting
/// the CommonMark/GFM rendering of the model.
/// </summary>
/// <remarks>
/// <para>
/// Markdown states less than HTML by design: no alignment, no colour, no page breaks.
/// The information the model carries that Markdown cannot state renders as inline markers
/// (comments, revisions, content controls, notes), the same rule the HTML and PDF paths
/// follow. What is dropped is documented on <c>WordDocument.ToMarkdown</c>.
/// </para>
/// </remarks>
internal static class MarkdownConverter
{
    /// <summary>Converts the model to a Markdown document.</summary>
    public static string Convert(DocumentModel model)
    {
        ArgumentNullException.ThrowIfNull(model);

        var sb = new StringBuilder();
        var visitor = new BodyVisitor(sb);

        foreach (var element in model.Elements)
            element.Accept(visitor, null);

        visitor.Flush();
        return sb.ToString().TrimEnd('\n') + (sb.Length > 0 ? "\n" : string.Empty);
    }

    /// <summary>
    /// The characters that carry Markdown meaning: a backslash, the code and emphasis
    /// delimiters, the link and token delimiters, the heading and image starts, the
    /// table pipe, and the angle brackets a renderer would pass through as HTML.
    /// </summary>
    private const string MarkdownSpecials = "\\`*_{}[]#!|<>";

    /// <summary>
    /// Escapes every Markdown-significant character in <paramref name="text"/>, so
    /// document content renders as content — a <c>*</c> in a CV is a star, not the
    /// start of emphasis.
    /// </summary>
    private static string Escape(string text)
    {
        if (string.IsNullOrEmpty(text))
            return text;

        var sb = new StringBuilder(text.Length + 16);
        foreach (var c in text)
        {
            if (MarkdownSpecials.Contains(c))
                sb.Append('\\');
            sb.Append(c);
        }
        return sb.ToString();
    }

    private static string EscapeCell(string text)
        => Escape(text).Replace("\r\n", "<br>").Replace("\n", "<br>");

    /// <summary>The visitor that writes Markdown into the document's StringBuilder.</summary>
    private sealed class BodyVisitor(StringBuilder sb) : IElementVisitor
    {
        /// <summary>The open ordered-list counter, if a numbered list is open.</summary>
        private int _numberedCounter;

        /// <summary>Footnote and endnote numbering, for notes that carry no number of their own.</summary>
        private int _footnoteCounter;
        private int _endnoteCounter;

        public void Visit(WordParagraph paragraph, IRenderTarget? target)
        {
            _numberedCounter = 0; // a paragraph ends any open numbered list
            var level = paragraph.HeadingLevel is { } h ? Math.Clamp(h, 1, 6) : 0;
            if (level > 0)
                sb.Append(new string('#', level)).Append(' ');

            sb.AppendLine(Inline(paragraph));
            sb.AppendLine();
        }

        /// <summary>
        /// The paragraph as one line of Markdown: runs when present (each with its own
        /// emphasis), the paragraph's properties as the fallback — and the only source
        /// when the paragraph has no runs at all (which is what a loaded document has).
        /// </summary>
        private static string Inline(WordParagraph paragraph)
        {
            var runs = paragraph.Runs;
            if (runs.Count == 0)
                return Emphasize(paragraph.Text, paragraph.Bold, paragraph.Italic, paragraph.Strike);

            return string.Concat(runs.Select(run => RunMarkdown(run, paragraph)));
        }

        private static string RunMarkdown(WordRun run, WordParagraph paragraph)
        {
            // Effective emphasis: the run states it, or the paragraph does.
            return Emphasize(run.Text, run.Bold ?? paragraph.Bold, run.Italic ?? paragraph.Italic, run.Strike ?? paragraph.Strike);
        }

        /// <summary>
        /// Wraps text in Markdown emphasis markers. Whitespace stays <em>outside</em> the
        /// markers: CommonMark does not close an emphasis run that ends in a space
        /// (<c>**bold **</c> is literal text, not strong), and runs frequently split
        /// mid-phrase with trailing spaces.
        /// </summary>
        private static string Emphasize(string text, bool bold, bool italic, bool strike)
        {
            if (string.IsNullOrEmpty(text))
                return text;

            // Escape first: the markers below are ours, the content's own
            // significance is neutralised.
            text = Escape(text);

            var lead = text.Length - text.TrimStart().Length;
            var trail = text.Length - text.TrimEnd().Length;
            if (lead + trail >= text.Length)
                return text; // all whitespace — nothing to emphasize

            var core = text.Substring(lead, text.Length - lead - trail);
            if (strike) core = $"~~{core}~~";
            if (italic) core = $"*{core}*";
            if (bold) core = $"**{core}**";

            return text.Substring(0, lead) + core + text.Substring(text.Length - trail);
        }

        public void Visit(WordTable table, IRenderTarget? target)
        {
            _numberedCounter = 0;
            // A pipe table needs a header row; the first row serves as it. Column and
            // row spans have no Markdown equivalent and are dropped — documented.
            foreach (var row in table.Rows)
            {
                sb.Append('|');
                foreach (var cell in row.Cells)
                    sb.Append(' ').Append(EscapeCell(cell.Text)).Append(" |");
                sb.AppendLine();
            }

            if (table.Rows.Count > 0)
            {
                var columns = table.Rows[0].Cells.Count;
                sb.Append('|');
                for (var i = 0; i < Math.Max(columns, 1); i++)
                    sb.Append(" --- |");
                sb.AppendLine();
            }
            sb.AppendLine();
        }

        public void Visit(WordRule rule, IRenderTarget? target)
        {
            _numberedCounter = 0;
            sb.AppendLine("---");
            sb.AppendLine();
        }

        public void Visit(WordSection section, IRenderTarget? target)
        {
            // Markdown has no page — the break is dropped, documented on ToMarkdown.
        }

        public void Visit(WordImage image, IRenderTarget? target)
        {
            _numberedCounter = 0;
            var mime = $"image/{image.Format.ToLowerInvariant()}";
            sb.AppendLine($"![{image.Format}](data:{mime};base64,{System.Convert.ToBase64String(image.Data)})");
            sb.AppendLine();
        }

        public void Visit(WordHyperlink hyperlink, IRenderTarget? target)
        {
            _numberedCounter = 0;
            // shortcut: the URL is emitted as stated — a URL carrying ) or ( would
            // end the link early; escaping it would change the destination.
            sb.AppendLine($"[{Escape(hyperlink.Text)}]({hyperlink.Url})");
            sb.AppendLine();
        }

        public void Visit(WordListItem listItem, IRenderTarget? target)
        {
            if (listItem.IsNumbered)
                sb.AppendLine($"{++_numberedCounter}. {Escape(listItem.Text)}");
            else
                sb.AppendLine($"- {Escape(listItem.Text)}");
        }

        /// <summary>Ends the document: nothing is open in Markdown between blocks.</summary>
        public void Flush()
        {
            _numberedCounter = 0;
        }

        public void Visit(WordField field, IRenderTarget? target)
        {
            _numberedCounter = 0;
            // shortcut: field text is not escaped — the placeholders are this
            // converter's own markup, and a resolved value is a date, a name or
            // a URL, none of which the renderer treats as markup in practice.
            AppendLine(FieldText.Of(field));
        }

        public void Visit(WordBookmark bookmark, IRenderTarget? target)
        {
            _numberedCounter = 0;
            AppendLine(Escape(bookmark.Text));
        }

        public void Visit(WordFootnote footnote, IRenderTarget? target)
        {
            _numberedCounter = 0;
            // Markdown has no page-bottom note area — same inline rendering as the PDF.
            var number = footnote.ReferenceNumber > 0 ? footnote.ReferenceNumber : ++_footnoteCounter;
            AppendLine($"{number}. {Escape(footnote.Text)}");
        }

        public void Visit(WordEndnote endnote, IRenderTarget? target)
        {
            _numberedCounter = 0;
            var number = endnote.ReferenceNumber > 0 ? endnote.ReferenceNumber : ++_endnoteCounter;
            AppendLine($"{number}. {Escape(endnote.Text)}");
        }

        public void Visit(WordComment comment, IRenderTarget? target)
        {
            _numberedCounter = 0;
            var author = string.IsNullOrWhiteSpace(comment.Author) ? null : $" — {Escape(comment.Author)}";
            AppendLine($"[comment{author}] {Escape(comment.Text)}");
        }

        public void Visit(WordContentControl control, IRenderTarget? target)
        {
            _numberedCounter = 0;
            var tag = Escape(control.Tag);
            var label = string.IsNullOrWhiteSpace(control.Alias) ? tag : $"{tag} — {Escape(control.Alias)}";
            AppendLine($"[{label}] {Escape(control.Text)}");
        }

        public void Visit(WordTableOfContents toc, IRenderTarget? target)
        {
            _numberedCounter = 0;
            AppendLine(Escape(toc.Placeholder ?? "Table of contents."));
        }

        public void Visit(WordRevision revision, IRenderTarget? target)
        {
            _numberedCounter = 0;
            var author = string.IsNullOrWhiteSpace(revision.Author) ? null : $" — {Escape(revision.Author)}";
            var kind = revision.Kind == WordRevisionKind.Insertion ? "insertion" : "deletion";
            AppendLine($"[{kind}{author}] {Escape(revision.Text)}");
        }

        private void AppendLine(string text)
        {
            sb.AppendLine(text);
            sb.AppendLine();
        }
    }
}