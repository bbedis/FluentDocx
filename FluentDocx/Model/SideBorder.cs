namespace FluentDocx.Model;

/// <summary>
/// One side of a table's border: the line's style, its colour and — when the source
/// states them — its weight and its distance from the text.
/// </summary>
/// <param name="Style">The line style. <see cref="WordBorder.None"/> means the side has no line.</param>
/// <param name="Color">The line's colour, or <see langword="null"/> for black.</param>
/// <param name="WidthPt">The line weight in points from <c>w:sz</c> (eighths of a point),
/// or <see langword="null"/> when the source states none — the renderer then falls back
/// to the style's default weight.</param>
/// <param name="SpacePt">The gap in points between the text and the line's near edge,
/// from <c>w:space</c>, or <see langword="null"/> when the source states none — the
/// renderer then draws the line at the text edge, with no gap. Word states one on a
/// paragraph rule it writes (<c>w:space="1"</c>); a side that states none is drawn
/// tight, the answer the engine gave before the attribute was read.</param>
/// <remarks>
/// Internal: a side's border is a detail of how a table is drawn, not a thing a caller
/// holds. <see cref="WordTable.Borders(WordBorderSide, WordBorder, WordColor)"/> is how a
/// caller sets one.
/// </remarks>
internal readonly record struct SideBorder(
    WordBorder Style, WordColor? Color, double? WidthPt = null, double? SpacePt = null);