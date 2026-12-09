namespace FluentDocx.Rendering;

/// <summary>
/// One laid-out line of text: its height, and the positioned fragments that make it up.
/// </summary>
/// <remarks>
/// This is what the pagination engine counts and what the renderer paints. Keeping the
/// two apart is the point: the geometry is decided once, here, and a renderer that
/// disagrees about how to paint it cannot change where the text goes.
/// </remarks>
internal sealed class LaidLine
{
    /// <summary>The line's height in points — what pagination advances by.</summary>
    public double Height { get; init; }

    /// <summary>
    /// Where the line's baseline sits, in points from the line's top: the ascent of the
    /// tallest face on it. A renderer draws a fragment at <c>lineTop + Baseline +
    /// fragment.Baseline</c>. The line-spacing rules change <see cref="Height"/>, not
    /// this — the extra space a rule adds falls below the text.
    /// </summary>
    public double Baseline { get; init; }

    /// <summary>The positioned fragments, in reading order.</summary>
    public IReadOnlyList<TextFragment> Fragments { get; init; } = [];
}

/// <summary>
/// A span of text placed at a known position on a laid-out line.
/// </summary>
/// <param name="Text">The text. A run split by a wrap appears as two fragments.</param>
/// <param name="X">Where the span starts, in points from the page's left margin.</param>
/// <param name="Baseline">
/// The baseline's offset from the line's baseline, in points: negative for a
/// superscript, positive for a subscript, zero for normal text.
/// </param>
/// <param name="Font">The font the span is set in, at its final size.</param>
internal sealed record TextFragment(string Text, double X, double Baseline, FontSpec Font)
{
    /// <summary>
    /// The resolved decorations the renderer paints with. Geometry never reads these;
    /// they ride along so a fragment painted in one style cannot be confused with a
    /// neighbouring one.
    /// </summary>
    public RunDecorations Decorations { get; init; }
}