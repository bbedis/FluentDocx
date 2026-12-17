namespace FluentDocx.Model;

/// <summary>
/// An external hyperlink element. Renders as a clickable link in DOCX (with an external
/// relationship) and in the PDF export. The text portion is styled like the runs inside it.
/// </summary>
public sealed class WordHyperlink : WordElement
{
    /// <summary>Accepts a visitor for polymorphic dispatch.</summary>
    internal override void Accept(IElementVisitor visitor, IRenderTarget? target) => visitor.Visit(this, target);

    /// <inheritdoc/>
    internal override void ApplyTo(DocumentModel target) =>
        target.Add(new WordHyperlink(Text, Url));

    /// <summary>Display text shown to the user. Settable inside the assembly so redaction can clear it.</summary>
    public string Text { get; internal set; }

    /// <summary>The external URL this hyperlink resolves to.</summary>
    public string Url { get; }

    internal WordHyperlink(string text, string url)
    {
        Text = text ?? throw new ArgumentNullException(nameof(text));
        Url  = url   ?? throw new ArgumentNullException(nameof(url));
    }
}
