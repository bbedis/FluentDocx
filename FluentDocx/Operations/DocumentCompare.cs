using FluentDocx.Model;

namespace FluentDocx.Operations;

/// <summary>
/// Reports how two documents differ.
/// </summary>
/// <remarks>
/// <para>
/// This produces a report, not a document. Aspose.Words' <c>Document.Compare</c> emits a
/// merged <c>.docx</c> carrying the differences as revisions; that is a different and much
/// larger feature, and this library states which of the two it implements rather than
/// claiming "compare" generically.
/// </para>
/// <para>
/// Pairing is positional — see <see cref="DocumentComparison"/>.
/// </para>
/// </remarks>
internal static class DocumentCompare
{
    /// <summary>Compares two documents element by element.</summary>
    public static DocumentComparison Compare(WordDocument left, WordDocument right)
    {
        ArgumentNullException.ThrowIfNull(left);
        ArgumentNullException.ThrowIfNull(right);

        var before = left.Model.Elements;
        var after = right.Model.Elements;

        var shared = Math.Min(before.Count, after.Count);
        var added = new List<string>();
        var removed = new List<string>();
        var changed = new List<string>();

        for (var i = 0; i < shared; i++)
        {
            var a = Describe(before[i]);
            var b = Describe(after[i]);
            if (!string.Equals(a, b, StringComparison.Ordinal))
                changed.Add($"{a} → {b}");
        }

        for (var i = shared; i < before.Count; i++)
            removed.Add(Describe(before[i]));

        for (var i = shared; i < after.Count; i++)
            added.Add(Describe(after[i]));

        var identical = changed.Count == 0 && added.Count == 0 && removed.Count == 0;
        return DocumentComparison.Of(identical, added, removed, changed);
    }

    /// <summary>
    /// What an element contributes to the comparison: its kind and the text it carries.
    /// The kind is part of it on purpose — a bullet is not a paragraph that happens to
    /// read the same, and a comparison that missed that would report nothing.
    /// </summary>
    private static string Describe(WordElement element) => element switch
    {
        WordParagraph paragraph => $"paragraph: {paragraph.Text}",
        WordListItem item => $"{(item.IsNumbered ? "number" : "bullet")}: {item.Text}",
        WordHyperlink hyperlink => $"hyperlink: {hyperlink.Text}",
        WordFootnote footnote => $"footnote: {footnote.Text}",
        WordEndnote endnote => $"endnote: {endnote.Text}",
        WordComment comment => $"comment: {comment.Text}",
        WordBookmark bookmark => $"bookmark: {bookmark.Text}",
        WordContentControl control => $"content control: {control.Text}",
        WordField field => $"field {field.Kind}: {field.DisplayResult}",
        WordImage image => $"image: {image.Format}",
        WordTable table => $"table: {DescribeCells(table)}",
        WordSection => "section break",
        _ => element.GetType().Name,
    };

    /// <summary>A table's cells, in order, as the text it contributes.</summary>
    private static string DescribeCells(WordTable table) => string.Join(
        " | ",
        table.Rows.Select(row => string.Join(", ", row.Cells.Select(cell => cell.Text))));
}