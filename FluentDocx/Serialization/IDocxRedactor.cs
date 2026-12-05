using FluentDocx.Abstractions;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Strategy interface for text redaction/masking on loaded documents.
/// Extends <see cref="Abstractions.IDocxRedactor"/> for stream-based redaction.
/// </summary>
public interface IDocxRedactor : Abstractions.IDocxRedactor
{
    /// <summary>
    /// Redacts (clears) paragraph/bullet/number text matching the selector on a loaded document.
    /// </summary>
    void Redact(WordDocument document, System.Func<string, bool> selector);
}
