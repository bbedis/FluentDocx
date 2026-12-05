namespace FluentDocx.Serialization;

using FluentDocx.Model;

/// <summary>
/// Redacts paragraphs where text contains the selector substring.
/// </summary>
public sealed class ContainsRedactor : IDocxRedactor, Abstractions.IDocxRedactor
{
    /// <inheritdoc cref="Abstractions.IDocxRedactor.Redact" />
    void Abstractions.IDocxRedactor.Redact(System.IO.Stream source, System.IO.Stream target)
    {
        throw new System.NotImplementedException("Use Redact(WordDocument, Func<string, bool>) for document-level redaction.");
    }

    /// <inheritdoc />
    public void Redact(WordDocument document, Func<string, bool> selector)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(selector);

        foreach (var element in document.Elements)
        {
            if (element is WordParagraph para && !string.IsNullOrEmpty(para.Text) && selector(para.Text))
                para.Text = string.Empty;
            else if (element is WordListItem item && !string.IsNullOrEmpty(item.Text) && selector(item.Text))
                item.Text = string.Empty;
        }
    }
}
