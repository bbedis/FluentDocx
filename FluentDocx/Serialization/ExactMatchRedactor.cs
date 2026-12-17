namespace FluentDocx.Serialization;

using FluentDocx.Model;

/// <summary>
/// Redacts document text where the selector matches exactly.
/// </summary>
public sealed class ExactMatchRedactor : IDocxRedactor
{
    /// <inheritdoc />
    public void Redact(WordDocument document, Func<string, bool> selector)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(selector);

        foreach (var target in RedactionScope.Carriers(document))
        {
            if (selector(target.Text))
                target.Set(string.Empty);
        }
    }
}
