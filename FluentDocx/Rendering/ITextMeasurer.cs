namespace FluentDocx.Rendering;

/// <summary>
/// Measures the numbers the layout engine needs from a text engine: how far text
/// advances, and how tall a face stands above and below the baseline. Wrapping and
/// line height are geometry, and geometry needs numbers rather than a canvas.
/// </summary>
/// <remarks>
/// Dependency inversion in its smallest useful form. <see cref="TextLineLayout"/> lays
/// out against this and never against Skia, so the wrapping and height rules can be
/// tested exactly (against a measurer with known metrics) and a different text engine
/// could be dropped in without touching the pagination code.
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

    /// <summary>
    /// The distance, in points, the face in <paramref name="spec"/> stands above the
    /// baseline — always positive; a renderer places the baseline this far below the
    /// line's top.
    /// </summary>
    /// <param name="spec">The font to measure.</param>
    /// <returns>The ascent, in points.</returns>
    double MeasureAscent(FontSpec spec);

    /// <summary>
    /// The distance, in points, the face in <paramref name="spec"/> stands below the
    /// baseline — always positive.
    /// </summary>
    /// <param name="spec">The font to measure.</param>
    /// <returns>The descent, in points.</returns>
    double MeasureDescent(FontSpec spec);

    /// <summary>
    /// The height, in points, of a single-spaced line set in the face of
    /// <paramref name="spec"/>: the face's full line height — ascent, descent and the
    /// line gap Word's single spacing carries — not ascent plus descent alone. Word's
    /// single-spaced line stands at this height; a line that stood at ascent plus
    /// descent alone would be tighter than the page Word shows.
    /// </summary>
    /// <param name="spec">The font to measure.</param>
    /// <returns>The single-spaced line height, in points.</returns>
    double MeasureLineHeight(FontSpec spec);
}