using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Exports a <see cref="WordDocument"/> model to a <c>.pdf</c> stream.
/// </summary>
public interface IPdfExporter
{
    /// <summary>Writes <paramref name="doc"/> to <paramref name="target"/> as a PDF.</summary>
    void Export(WordDocument doc, Stream target);
}
