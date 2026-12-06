namespace FluentDocx.Model;

/// <summary>
/// A tracked change — text that was inserted or deleted and is still awaiting a
/// decision (ISO/IEC 29500-1 §17.13.5).
/// </summary>
/// <remarks>
/// <para>
/// One element type covers both kinds because they are the same shape with different
/// emission: <see cref="WordRevisionKind.Insertion"/> becomes <c>w:ins</c> wrapping a
/// run, <see cref="WordRevisionKind.Deletion"/> becomes <c>w:del</c> wrapping a run
/// whose text is <c>w:delText</c>. Splitting them would double the visitor overloads
/// for no gain.
/// </para>
/// <para>
/// <see cref="AcceptTrackedChanges"/> and <see cref="RejectTrackedChanges"/> resolve
/// them: an accepted insertion becomes ordinary content, a rejected deletion does too,
/// and the other kind disappears.
/// </para>
/// </remarks>
public sealed class WordRevision : WordElement
{
    /// <inheritdoc/>
    internal override void Accept(IElementVisitor visitor, IRenderTarget? target) => visitor.Visit(this, target);

    /// <inheritdoc/>
    internal override void ApplyTo(DocumentModel target)
    {
        var clone = new WordRevision(Kind)
        {
            Text = Text,
            Author = Author,
            Date = Date,
            RevisionId = RevisionId,
        };
        target.Add(clone);
    }

    /// <summary>Whether this change inserted or deleted its text.</summary>
    public WordRevisionKind Kind { get; }

    /// <summary>The text the change applies to.</summary>
    public string Text { get; set; } = string.Empty;

    /// <summary>The author attributed to the change.</summary>
    public string Author { get; set; } = string.Empty;

    /// <summary>When the change was made. <see langword="null"/> omits <c>w:date</c>.</summary>
    public DateTime? Date { get; set; }

    /// <summary>
    /// The change id. Zero (default) means the serializer allocates the next sequential
    /// id; explicit ids are the caller's responsibility to keep unique.
    /// </summary>
    public int RevisionId { get; set; }

    /// <summary>Creates a change of the given kind.</summary>
    public WordRevision(WordRevisionKind kind) => Kind = kind;

    /// <summary>Creates a change of the given kind, applying it to <paramref name="text"/>.</summary>
    public WordRevision(WordRevisionKind kind, string text)
    {
        Kind = kind;
        Text = text ?? string.Empty;
    }
}