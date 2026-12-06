using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Reads an existing <c>.docx</c> stream and extracts its model into a <see cref="WordDocument"/>.
/// Depends on <c>DocumentFormat.OpenXml</c> only in the concrete implementation — the model
/// layer never imports Open XML types, and neither does this contract.
/// </summary>
public interface IDocxLoader
{
    /// <summary>Load all elements from a .docx stream into the target document.</summary>
    void Load(WordDocument target, System.IO.Stream source);

    /// <summary>Extract document properties without loading full elements.</summary>
    WordProperties ExtractProperties(System.IO.Stream source);
}