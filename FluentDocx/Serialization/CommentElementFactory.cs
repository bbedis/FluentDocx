namespace FluentDocx.Serialization;

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

/// <summary>
/// Constructs the OOXML nodes for comments
/// (ISO/IEC 29500-1 §17.13.1 — <c>w:comment</c> in the comments part, the
/// <c>w:commentRangeStart</c> / <c>w:commentRangeEnd</c> /
/// <c>w:commentReference</c> triple in the body).
/// </summary>
/// <remarks>
/// Single responsibility: pure node construction. It never touches the package, so
/// it can be reasoned about and tested on its own; the package-part lifecycle
/// belongs to <see cref="CommentPartWriter"/>.
/// </remarks>
internal static class CommentElementFactory
{
    /// <summary>
    /// Creates the comment entry stored in the comments part, keyed by
    /// <paramref name="id"/> — the same id the anchored range in the body uses.
    /// </summary>
    public static Comment CreateComment(int id, WordComment comment)
    {
        ArgumentNullException.ThrowIfNull(comment);

        var node = new Comment { Id = id.ToString(System.Globalization.CultureInfo.InvariantCulture) };

        if (!string.IsNullOrEmpty(comment.Author))
            node.Author = comment.Author;

        if (!string.IsNullOrEmpty(comment.Initials))
            node.Initials = comment.Initials;

        if (comment.Date is DateTime date)
            node.Date = date;

        node.AppendChild(CreateTextParagraph(comment.Text));
        return node;
    }

    /// <summary>
    /// Creates the inline body paragraph carrying the anchored range that points at
    /// comment <paramref name="id"/>: range start, range end, then the reference run.
    /// </summary>
    public static Paragraph CreateCommentRangeParagraph(int id)
    {
        var key = id.ToString(System.Globalization.CultureInfo.InvariantCulture);

        var paragraph = new Paragraph();
        paragraph.AppendChild(new CommentRangeStart { Id = key });
        paragraph.AppendChild(new CommentRangeEnd { Id = key });
        paragraph.AppendChild(new Run(new CommentReference { Id = key }));

        return paragraph;
    }

    /// <summary>
    /// A paragraph containing the comment text. <c>xml:space="preserve"</c> keeps
    /// leading/trailing whitespace that Word would otherwise trim.
    /// </summary>
    private static Paragraph CreateTextParagraph(string? text)
        => new Paragraph(new Run(new Text(text ?? string.Empty) { Space = SpaceProcessingModeValues.Preserve }));
}