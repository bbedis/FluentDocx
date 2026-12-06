using FluentDocx.Model;

namespace FluentDocx.Operations;

/// <summary>
/// Divides a document into several documents, one per section.
/// </summary>
/// <remarks>
/// <para>
/// A <see cref="WordSection"/> is a section break: the content before it ends a section
/// and the content after it begins the next. Splitting walks the element list and starts
/// a new document at each break. The break itself is not carried across — a part is a
/// document of its own, so a separator between two of them means nothing.
/// </para>
/// <para>
/// Only <em>content</em> is copied, per <see cref="DocumentModel.CloneContent"/>. Styles,
/// properties, header and footer, orientation and the watermark stay with the source.
/// </para>
/// <para>
/// There is no page-based split. Page numbers come from a page-layout engine, which
/// FluentDocx does not have (§G.3); a section is the only unit the model can divide on.
/// </para>
/// </remarks>
internal static class DocumentSplitter
{
    /// <summary>
    /// Splits <paramref name="document"/> at its section breaks. A document with no
    /// breaks yields a single part carrying all of its content.
    /// </summary>
    public static IReadOnlyList<WordDocument> SplitBySection(WordDocument document)
    {
        ArgumentNullException.ThrowIfNull(document);

        var parts = new List<WordDocument>();
        var current = WordDocument.Create(document.Options);

        foreach (var element in document.Model.Elements)
        {
            if (element is WordSection)
            {
                parts.Add(current);
                current = WordDocument.Create(document.Options);
                continue;
            }

            element.ApplyTo(current.Model);
        }

        parts.Add(current);
        return parts;
    }
}