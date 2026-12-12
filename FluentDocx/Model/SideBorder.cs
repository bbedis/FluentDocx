namespace FluentDocx.Model;

/// <summary>
/// One side of a table's border: the line's style, its colour and — when the source
/// states one — its weight.
/// </summary>
/// <param name="Style">The line style. <see cref="WordBorder.None"/> means the side has no line.</param>
/// <param name="Color">The line's colour, or <see langword="null"/> for black.</param>
/// <param name="WidthPt">The line weight in points from <c>w:sz</c> (eighths of a point),
/// or <see langword="null"/> when the source states none — the renderer then falls back
/// to the style's default weight.</param>
/// <remarks>
/// Internal: a side's border is a detail of how a table is drawn, not a thing a caller
/// holds. <see cref="WordTable.Borders(WordBorderSide, WordBorder, WordColor)"/> is how a
/// caller sets one.
/// </remarks>
internal readonly record struct SideBorder(WordBorder Style, WordColor? Color, double? WidthPt = null);