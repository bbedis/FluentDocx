namespace FluentDocx.Rendering;

/// <summary>
/// Measures how far text advances. The layout engine's only dependence on a text
/// engine: wrapping is geometry, and geometry needs numbers rather than a canvas.
/// </summary>
/// <remarks>
/// Dependency inversion in its smallest useful form. <see cref="TextLineLayout"/> wraps
/// against this and never against Skia, so the wrapping rules can be tested exactly
/// (against a measurer with a known advance) and a different text engine could be
/// dropped in without touching the pagination code.
/// </remarks>
internal interface ITextMeasurer
{
    /// <summary>
    /// The advance width, in points, of <paramref name="text"/> set in
    /// <paramref name="spec"/>.
    /// </summary>
    /// <param name="spec">The font the text is set in.</param>
    /// <param name="text">The text to measure. Empty is valid and measures zero.</param>
    /// <returns>The advance, in points.</returns>
    double MeasureWidth(FontSpec spec, string text);
}