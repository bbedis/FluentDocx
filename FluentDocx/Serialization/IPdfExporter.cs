using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Exports an in-memory <see cref="WordDocument"/> model to a <c>.pdf</c> stream.
/// A strategy in the Strategy pattern, paired with <see cref="IDocxSerializer"/>: the model
/// is the source of truth and either writer consumes it.
/// </summary>
public interface IPdfExporter
{
    /// <summary>Writes <paramref name="doc"/> to <paramref name="target"/> as a PDF.</summary>
    void Export(WordDocument doc, System.IO.Stream target);
}