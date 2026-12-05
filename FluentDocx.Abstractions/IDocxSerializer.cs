using System.IO;

namespace FluentDocx.Abstractions;

/// <summary>
/// Serializes a document model to a Word <c>.docx</c> stream.
/// Implementations (e.g., Open XML SDK-based) live in the <c>FluentDocx</c> assembly.
/// </summary>
public interface IDocxSerializer
{
    /// <summary>Writes <paramref name="document"/> to <paramref name="target"/> as a <c>.docx</c> package.</summary>
    void Serialize(object document, Stream target);
}
