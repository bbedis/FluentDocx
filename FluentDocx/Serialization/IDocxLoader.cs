using FluentDocx.Model;
using FluentDocx.Abstractions;

namespace FluentDocx.Serialization;

/// <summary>
/// Reads an existing .docx stream and extracts its model into a <see cref="WordDocument"/>.
/// Extends <see cref="Abstractions.IDocxLoader"/> for typed access.
/// Depends on <c>DocumentFormat.OpenXml</c> only in the concrete implementation —
/// the model layer never imports Open XML types.
/// </summary>
public interface IDocxLoader : Abstractions.IDocxLoader
{
    /// <summary>Load all elements from a .docx stream into the target document.</summary>
    void Load(WordDocument target, System.IO.Stream source);

    /// <summary>Extract document properties without loading full elements.</summary>
    new WordProperties ExtractProperties(System.IO.Stream source);
}
