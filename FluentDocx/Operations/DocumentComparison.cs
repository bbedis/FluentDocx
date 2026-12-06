namespace FluentDocx.Operations;

/// <summary>
/// What differs between two documents.
/// </summary>
/// <remarks>
/// <para>
/// The comparison is <em>positional</em>: elements are paired by their place in the
/// document, not by identity. A document that gained an element at the front therefore
/// reports the whole tail as changed, not one insertion. That is deliberate — a smarter
/// alignment needs a diff algorithm over a model whose elements have no shared key — and
/// it is stated here rather than hidden.
/// </para>
/// <para>
/// An element contributes the text it carries; the ones that carry none (an image, a
/// section break, a table) contribute a marker naming what they are.
/// </para>
/// </remarks>
public sealed class DocumentComparison
{
    private DocumentComparison(
        bool isIdentical,
        IReadOnlyList<string> added,
        IReadOnlyList<string> removed,
        IReadOnlyList<string> changed)
    {
        IsIdentical = isIdentical;
        Added = added;
        Removed = removed;
        Changed = changed;
    }

    /// <summary><see langword="true"/> when the two documents carry the same content.</summary>
    public bool IsIdentical { get; }

    /// <summary>Content present only in the second document.</summary>
    public IReadOnlyList<string> Added { get; }

    /// <summary>Content present only in the first document.</summary>
    public IReadOnlyList<string> Removed { get; }

    /// <summary>Content at the same position whose text differs.</summary>
    public IReadOnlyList<string> Changed { get; }

    internal static DocumentComparison Of(
        bool isIdentical,
        IReadOnlyList<string> added,
        IReadOnlyList<string> removed,
        IReadOnlyList<string> changed) => new(isIdentical, added, removed, changed);
}