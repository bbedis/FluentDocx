namespace FluentDocx.Model;

/// <summary>
/// What a <see cref="WordRevision"/> did to the document.
/// </summary>
public enum WordRevisionKind
{
    /// <summary>Text that was added — emitted as <c>w:ins</c>.</summary>
    Insertion,

    /// <summary>Text that was removed — emitted as <c>w:del</c>.</summary>
    Deletion,
}