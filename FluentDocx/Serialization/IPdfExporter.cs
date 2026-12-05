using FluentDocx.Model;
using FluentDocx.Abstractions;

namespace FluentDocx.Serialization;

/// <summary>
/// Exports a <see cref="WordDocument"/> model to a <c>.pdf</c> stream.
/// Extends <see cref="Abstractions.IPdfExporter"/> for typed access.
/// </summary>
public interface IPdfExporter : Abstractions.IPdfExporter
{
    /// <summary>Writes <paramref name="doc"/> to <paramref name="target"/> as a PDF.</summary>
    void Export(WordDocument doc, System.IO.Stream target);
}
