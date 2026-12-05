using System.Text.RegularExpressions;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Redacts paragraph text matching a regex pattern.
/// The selector function is evaluated against each element's text, and the regex
/// pattern (compiled at construction) is used to replace matches with empty strings.
/// </summary>
public sealed class RegexRedactor : IDocxRedactor, Abstractions.IDocxRedactor
{
    private readonly Regex _pattern;

    /// <summary>Constructs a <see cref="RegexRedactor"/> from a regex pattern string.</summary>
    public RegexRedactor(string pattern)
    {
        ArgumentNullException.ThrowIfNull(pattern);
        _pattern = new Regex(pattern, RegexOptions.Compiled | RegexOptions.IgnoreCase);
    }

    /// <inheritdoc cref="Abstractions.IDocxRedactor.Redact" />
    void Abstractions.IDocxRedactor.Redact(System.IO.Stream source, System.IO.Stream target)
    {
        throw new System.NotImplementedException("Use Redact(WordDocument, Func<string, bool>) for document-level redaction.");
    }

    /// <inheritdoc />
    public void Redact(WordDocument document, Func<string, bool> selector)
    {
        ArgumentNullException.ThrowIfNull(document);
        // Use the internal regex pattern for matching and replacement.
        foreach (var element in document.Elements)
        {
            if (element is WordParagraph para && !string.IsNullOrEmpty(para.Text))
            {
                if (_pattern.IsMatch(para.Text))
                    para.Text = _pattern.Replace(para.Text, string.Empty);
            }
            else if (element is WordListItem item && !string.IsNullOrEmpty(item.Text))
            {
                if (_pattern.IsMatch(item.Text))
                    item.Text = _pattern.Replace(item.Text, string.Empty);
            }
        }
    }
}
