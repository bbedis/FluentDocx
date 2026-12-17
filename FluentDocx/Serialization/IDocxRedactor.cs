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
    /// Redacts (clears) the document's text matching the selector — paragraphs, bullets,
    /// table cells, headers and footers, notes, comments and every other text carrier.
    /// </summary>
    void Redact(WordDocument document, System.Func<string, bool> selector);
}