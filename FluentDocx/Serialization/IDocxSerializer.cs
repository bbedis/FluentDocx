using FluentDocx.Model;
using FluentDocx.Abstractions;

namespace FluentDocx.Serialization;

/// <summary>
/// Serializes a <see cref="WordDocument"/> model to a Word <c>.docx</c> stream.
/// Extends <see cref="Abstractions.IDocxSerializer"/> for typed access.
/// </summary>
public interface IDocxSerializer : Abstractions.IDocxSerializer
{
    /// <summary>Writes <paramref name="doc"/> to <paramref name="target"/> as a <c>.docx</c> package.</summary>
    void Serialize(WordDocument doc, System.IO.Stream target);
}
