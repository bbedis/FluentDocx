namespace FluentDocx.Model;

/// <summary>
/// A comment anchored to a position in the document — author, initials, date and
/// body text. The body text is stored in the comments part; the body of the
/// document carries an anchored range that points at it
/// (ISO/IEC 29500-1 §17.13.1).
/// </summary>
/// <remarks>
/// A comment is one logical thing, so it is one model element. The OOXML range
/// nodes (<c>w:commentRangeStart</c>, <c>w:commentRangeEnd</c>,
/// <c>w:commentReference</c>) are <em>emitted</em> by the serializer rather than
/// modelled as elements of their own: exposing them separately would let a caller
/// build an unpaired range, which Word rejects.
/// <para>
/// The range is a zero-length anchor at the comment's position — the flat element
/// model has no way to reference text that another element already owns. Wrapping
/// arbitrary existing content would need a range-reference API (a later slice).
/// </para>
/// </remarks>
public sealed class WordComment : WordElement
{
    /// <inheritdoc/>
    internal override void Accept(IElementVisitor visitor, QuestPDF.Infrastructure.IContainer? container) => visitor.Visit(this, container);

    /// <inheritdoc/>
    internal override void ApplyTo(WordDocument target)
    {
        var comment = new WordComment(Text)
        {
            Author = Author,
            Initials = Initials,
            Date = Date,
            CommentId = CommentId,
        };
        target.AddElement(comment);
    }

    /// <summary>The comment body — the text shown in the margin.</summary>
    public string Text { get; set; } = string.Empty;

    /// <summary>The author attributed to the comment.</summary>
    public string Author { get; set; } = string.Empty;

    /// <summary>The author's initials, shown beside the comment marker.</summary>
    public string? Initials { get; set; }

    /// <summary>The date the comment was made. <see langword="null"/> omits <c>w:date</c>.</summary>
    public DateTime? Date { get; set; }

    /// <summary>
    /// The comment id. Zero (default) means the serializer allocates the next
    /// sequential id; explicit ids are the caller's responsibility to keep unique.
    /// </summary>
    public int CommentId { get; set; }

    /// <summary>Creates a comment with the given body text.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="text"/> is <see langword="null"/>.</exception>
    public WordComment(string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        Text = text;
    }

    /// <summary>Creates an empty comment, for configuration via object initializer.</summary>
    public WordComment() { }
}