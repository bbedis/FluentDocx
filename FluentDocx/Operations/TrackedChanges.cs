using FluentDocx.Model;

namespace FluentDocx.Operations;

/// <summary>
/// Resolves the tracked changes in a document.
/// </summary>
/// <remarks>
/// <para>
/// Accepting keeps an insertion and drops a deletion; rejecting does the reverse. Either
/// way the surviving change becomes ordinary content — a paragraph carrying its text —
/// because once a decision is made it is no longer a change, it is text.
/// </para>
/// <para>
/// Both resolve <em>every</em> change in the document. Resolving one at a time needs a
/// handle on an individual <see cref="WordRevision"/>; that is a later slice, and the
/// document-wide operation is the one a caller reaches for first.
/// </para>
/// </remarks>
internal static class TrackedChanges
{
    /// <summary>Keeps every insertion, drops every deletion.</summary>
    public static void AcceptAll(WordDocument document)
    {
        ArgumentNullException.ThrowIfNull(document);
        document.Model.SetElements(Rewrite(document, WordRevisionKind.Insertion));
    }

    /// <summary>Drops every insertion, keeps every deletion.</summary>
    public static void RejectAll(WordDocument document)
    {
        ArgumentNullException.ThrowIfNull(document);
        document.Model.SetElements(Rewrite(document, WordRevisionKind.Deletion));
    }

    /// <summary>
    /// Walks the document, turning the changes of <paramref name="keep"/> into plain
    /// paragraphs and dropping the other kind.
    /// </summary>
    private static List<WordElement> Rewrite(WordDocument document, WordRevisionKind keep)
    {
        var rewritten = new List<WordElement>();

        foreach (var element in document.Model.Elements)
        {
            if (element is not WordRevision revision)
            {
                rewritten.Add(element);
                continue;
            }

            if (revision.Kind == keep)
                rewritten.Add(new WordParagraph(revision.Text));
        }

        return rewritten;
    }
}