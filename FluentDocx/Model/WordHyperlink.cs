namespace FluentDocx.Model;

/// <summary>
/// An external hyperlink element. Renders as a clickable link in DOCX (with an external
/// relationship) and QuestPDF. The text portion is styled like the runs inside it.
/// </summary>
public sealed class WordHyperlink : WordElement
{
    /// <summary>Accepts a visitor for polymorphic dispatch.</summary>
    internal override void Accept(IElementVisitor visitor, QuestPDF.Infrastructure.IContainer? container) => visitor.Visit(this, container);

    /// <inheritdoc/>
    internal override void ApplyTo(WordDocument target) =>
        target.AddElement(new WordHyperlink(Text, Url));

    /// <summary>Display text shown to the user.</summary>
    public string Text { get; }

    /// <summary>The external URL this hyperlink resolves to.</summary>
    public string Url { get; }

    internal WordHyperlink(string text, string url)
    {
        Text = text ?? throw new ArgumentNullException(nameof(text));
        Url  = url   ?? throw new ArgumentNullException(nameof(url));
    }
}
