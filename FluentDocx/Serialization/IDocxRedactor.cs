namespace FluentDocx.Serialization;

using FluentDocx.Model;

/// <summary>
/// Strategy interface for text redaction/masking on loaded documents.
/// </summary>
public interface IDocxRedactor
{
    /// <summary>
    /// Redacts (clears) paragraph/bullet/number text matching the selector on a loaded document.
    /// </summary>
    void Redact(WordDocument document, Func<string, bool> selector);
}
