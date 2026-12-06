using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Serializes an in-memory <see cref="WordDocument"/> model to a Word <c>.docx</c> stream.
/// This is a strategy in the Strategy pattern: <see cref="WordDocument"/> depends on this
/// abstraction rather than on <see cref="OpenXmlDocxSerializer"/>, so a caller may substitute
/// their own writer.
/// </summary>
/// <remarks>
/// The signature is typed on purpose. An earlier revision declared a second, type-erased
/// counterpart — <c>Serialize(object, Stream)</c> — which forced the document to be boxed on
/// the way in and unboxed on the way out, and made this typed overload unreachable through
/// the factory. Both are gone; the typed member is the only one.
/// </remarks>
public interface IDocxSerializer
{
    /// <summary>Writes <paramref name="doc"/> to <paramref name="target"/> as a <c>.docx</c> package.</summary>
    void Serialize(WordDocument doc, System.IO.Stream target);
}