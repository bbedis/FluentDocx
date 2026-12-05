namespace FluentDocx.Serialization;

using FluentDocx.Model;

/// <summary>
/// Redacts paragraphs where text matches the selector exactly.
/// </summary>
public sealed class ExactMatchRedactor : IDocxRedactor, Abstractions.IDocxRedactor
{
    /// <inheritdoc cref="Abstractions.IDocxRedactor.Redact" />
    void Abstractions.IDocxRedactor.Redact(System.IO.Stream source, System.IO.Stream target)
    {
        // Stream-based redaction delegates to document-level redaction.
        // The caller is responsible for loading, redacting, and serializing.
        throw new System.NotImplementedException("Use Redact(WordDocument, Func<string, bool>) for document-level redaction.");
    }

    /// <inheritdoc />
    public void Redact(WordDocument document, Func<string, bool> selector)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(selector);

        foreach (var element in document.Elements)
        {
            if (element is WordParagraph para && selector(para.Text))
                para.Text = string.Empty;
            else if (element is WordListItem item && selector(item.Text))
                item.Text = string.Empty;
        }
    }
}
