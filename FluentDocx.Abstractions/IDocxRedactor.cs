using System.IO;

namespace FluentDocx.Abstractions;

/// <summary>
/// Redacts text content from a <c>.docx</c> stream.
/// Implementations live in the <c>FluentDocx</c> assembly.
/// </summary>
public interface IDocxRedactor
{
    /// <summary>Redacts content from <paramref name="source"/> and writes to <paramref name="target"/>.</summary>
    void Redact(Stream source, Stream target);
}
