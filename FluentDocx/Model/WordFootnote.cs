namespace FluentDocx.Model;

/// <summary>
/// A footnote in a document — a note referenced by a superscript mark
/// inline in the body, whose text is rendered at the bottom of the page
/// (ISO/IEC 29500-1 §17.4.2).
/// </summary>
public sealed class WordFootnote : WordElement
{
    /// <inheritdoc/>
    internal override void Accept(IElementVisitor visitor, QuestPDF.Infrastructure.IContainer? container) => visitor.Visit(this, container);

    /// <inheritdoc/>
    internal override void ApplyTo(WordDocument target)
    {
        var footnote = new WordFootnote(Text) { ReferenceNumber = ReferenceNumber };
        target.AddElement(footnote);
    }

    /// <summary>The footnote text content.</summary>
    public string Text { get; set; } = string.Empty;

    /// <summary>
    /// The reference number shown inline. Zero (default) means the serializer
    /// auto-assigns the next sequential number; explicit numbers are the
    /// caller's responsibility to keep unique.
    /// </summary>
    public int ReferenceNumber { get; set; }

    /// <summary>Creates a footnote with the given text.</summary>
    public WordFootnote(string text)
    {
        Text = text ?? string.Empty;
    }

    /// <summary>Creates an empty footnote.</summary>
    public WordFootnote() { }
}