namespace FluentDocx.Rendering;

/// <summary>
/// The font a span of text is set in: family, emphasis, size and character spacing,
/// all in points. This is the layout engine's whole idea of a font — no Skia type
/// crosses this boundary, which is what keeps <c>Rendering/</c> independent of the
/// text engine it is measured against.
/// </summary>
/// <remarks>
/// A <see cref="readonly record struct"/>: comparing two specs compares their values, so
/// they can be used as dictionary keys and cached against.
/// </remarks>
/// <param name="FamilyName">The requested family, or null for the engine's default.</param>
/// <param name="Bold">Whether the face is bold.</param>
/// <param name="Italic">Whether the face is italic.</param>
/// <param name="SizePt">The size in points.</param>
/// <param name="Tracking">Character spacing (letter tracking) in points, per character.</param>
internal readonly record struct FontSpec(string? FamilyName, bool Bold, bool Italic, double SizePt, double Tracking)
{
    /// <summary>
    /// A copy of this spec at <paramref name="sizePt"/> — the scaling a super/subscript
    /// run needs, which changes both the advance and the line's height.
    /// </summary>
    /// <param name="sizePt">The new size, in points.</param>
    /// <returns>A spec identical in every other respect.</returns>
    public FontSpec WithSize(double sizePt) => this with { SizePt = sizePt };
}