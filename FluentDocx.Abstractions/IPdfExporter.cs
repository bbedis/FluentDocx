using System.IO;

namespace FluentDocx.Abstractions;

/// <summary>
/// Exports a document model to a <c>.pdf</c> stream.
/// Implementations (e.g., QuestPDF-based) live in the <c>FluentDocx</c> assembly.
/// </summary>
public interface IPdfExporter
{
    /// <summary>Writes <paramref name="document"/> to <paramref name="target"/> as a PDF.</summary>
    void Export(object document, Stream target);
}
