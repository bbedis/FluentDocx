namespace FluentDocx.Model;

/// <summary>
/// One side of a table's border: the line's style and its colour.
/// </summary>
/// <param name="Style">The line style. <see cref="WordBorder.None"/> means the side has no line.</param>
/// <param name="Color">The line's colour, or <see langword="null"/> for black.</param>
/// <remarks>
/// Internal: a side's border is a detail of how a table is drawn, not a thing a caller
/// holds. <see cref="WordTable.Borders(WordBorderSide, WordBorder, WordColor)"/> is how a
/// caller sets one.
/// </remarks>
internal readonly record struct SideBorder(WordBorder Style, WordColor? Color);