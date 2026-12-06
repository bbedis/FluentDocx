using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Strategy interface for text redaction/masking on a document model.
/// </summary>
/// <remarks>
/// The contract has exactly one member, because that is all any implementer wants.
/// An earlier revision also declared <c>Redact(Stream, Stream)</c>; all three redactors
/// threw <see cref="NotImplementedException"/> from it and a test suite asserted the throw,
/// which codified a member nobody wanted as though it were correct behaviour.
/// </remarks>
public interface IDocxRedactor
{
    /// <summary>
    /// Redacts (clears) paragraph/bullet/number text matching the selector on a document.
    /// </summary>
    void Redact(WordDocument document, System.Func<string, bool> selector);
}