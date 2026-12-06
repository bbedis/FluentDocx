namespace FluentDocx.Serialization;

using FluentDocx.Model;

/// <summary>
/// Redacts paragraphs where text matches the selector exactly.
/// </summary>
public sealed class ExactMatchRedactor : IDocxRedactor
{
    /// <inheritdoc />
    public void Redact(WordDocument document, Func<string, bool> selector)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(selector);

        foreach (var element in document.Model.Elements)
        {
            if (element is WordParagraph para && selector(para.Text))
                para.Text = string.Empty;
            else if (element is WordListItem item && selector(item.Text))
                item.Text = string.Empty;
        }
    }
}
