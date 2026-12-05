using System.IO;

namespace FluentDocx.Abstractions;

/// <summary>
/// Reads an existing <c>.docx</c> stream and extracts its model into a document.
/// Implementations live in the <c>FluentDocx</c> assembly.
/// </summary>
public interface IDocxLoader
{
    /// <summary>Load all elements from a <c>.docx</c> stream into the target document.</summary>
    void Load(object target, Stream source);

    /// <summary>Extract document properties without loading full elements.</summary>
    object ExtractProperties(Stream source);
}
