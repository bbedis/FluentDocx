namespace FluentDocx.Model;

/// <summary>
/// An endnote in a document — like a footnote, but its text is rendered at
/// the end of the document rather than the bottom of the page
/// (ISO/IEC 29500-1 §17.11.2).
/// </summary>
public sealed class WordEndnote : WordElement
{
    /// <inheritdoc/>
    internal override void Accept(IElementVisitor visitor, QuestPDF.Infrastructure.IContainer? container) => visitor.Visit(this, container);

    /// <inheritdoc/>
    internal override void ApplyTo(WordDocument target)
    {
        var endnote = new WordEndnote(Text) { ReferenceNumber = ReferenceNumber };
        target.AddElement(endnote);
    }

    /// <summary>The endnote text content.</summary>
    public string Text { get; set; } = string.Empty;

    /// <summary>
    /// The reference number shown inline. Zero (default) means the serializer
    /// auto-assigns the next sequential number; explicit numbers are the
    /// caller's responsibility to keep unique.
    /// </summary>
    public int ReferenceNumber { get; set; }

    /// <summary>Creates an endnote with the given text.</summary>
    public WordEndnote(string text)
    {
        Text = text ?? string.Empty;
    }

    /// <summary>Creates an empty endnote.</summary>
    public WordEndnote() { }
}