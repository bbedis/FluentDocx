using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Serializes a <see cref="WordDocument"/> model to a Word <c>.docx</c> stream.
/// </summary>
public interface IDocxSerializer
{
    /// <summary>Writes <paramref name="doc"/> to <paramref name="target"/> as a <c>.docx</c> package.</summary>
    void Serialize(WordDocument doc, Stream target);
}
