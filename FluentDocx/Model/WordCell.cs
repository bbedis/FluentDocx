namespace FluentDocx.Model;

/// <summary>
/// A single cell in a <see cref="WordRow"/>.
/// </summary>
public sealed class WordCell
{
    /// <summary>The cell text (legacy single-paragraph mode).</summary>
    public string Text { get; set; } = string.Empty;

    /// <summary>Whether the cell text is bold.</summary>
    public bool Bold { get; set; }

    /// <summary>Font size in points for text rendered in this cell. Null uses the paragraph default.</summary>
    public double? FontSize { get; set; }

    /// <summary>Shading fill color. null = no shading.</summary>
    public WordColor? ShadeColor { get; set; }

    /// <summary>Per-cell border style (overrides table-level borders when not null and not None).</summary>
    public WordBorder? CellBorder { get; set; }

    /// <summary>Per-cell border color (used when CellBorder is not null and not None).</summary>
    public WordColor? CellBorderColor { get; set; }

    /// <summary>
    /// The border drawn on each side of this cell, keyed by side. A side this map does not
    /// name falls back to <see cref="CellBorder"/>.
    /// </summary>
    /// <remarks>
    /// A section divider is a line on one side of a cell rather than a box around it, and
    /// <see cref="CellBorder"/> draws the same border on all four. The two coexist: a side
    /// named here wins, and a side not named here takes <see cref="CellBorder"/>.
    /// </remarks>
    internal IDictionary<WordBorderSide, SideBorder> BorderSides => _borders;

    private readonly Dictionary<WordBorderSide, SideBorder> _borders = new();

    /// <summary>
    /// Draws the border on the named sides of this cell only.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The sides not named are left to <see cref="CellBorder"/>, so a cell can carry a rule
    /// on one side and nothing on the rest:
    /// <c>c.Borders(WordBorderSide.Top, WordBorder.Single)</c>.
    /// </para>
    /// <para>
    /// Only the four edges are nameable. The inside lines
    /// (<see cref="WordBorderSide.InsideHorizontal"/> and
    /// <see cref="WordBorderSide.InsideVertical"/>) belong to a table, not to a cell.
    /// </para>
    /// </remarks>
    /// <exception cref="ArgumentOutOfRangeException">
    /// <paramref name="sides"/> names no side, or names a side a cell does not have.
    /// </exception>
    public WordCell Borders(WordBorderSide sides, WordBorder style, WordColor? color = null)
    {
        if (sides is WordBorderSide.None || (sides & ~CellEdges) != WordBorderSide.None)
        {
            throw new ArgumentOutOfRangeException(
                nameof(sides), sides,
                "Name the sides of the cell to draw — a cell has four edges and no inside lines.");
        }

        foreach (var side in CellSides)
        {
            if (sides.HasFlag(side))
                _borders[side] = new SideBorder(style, color);
        }

        return this;
    }

    /// <summary>
    /// The border drawn on one side of this cell: a side this cell named wins, a side it did
    /// not falls back to <see cref="CellBorder"/>, and a side neither named has no line.
    /// </summary>
    /// <remarks>
    /// Both serializers resolve a cell's borders through this, so the two agree on what a
    /// side that was never mentioned means.
    /// </remarks>
    internal SideBorder ResolveBorder(WordBorderSide side)
    {
        if (_borders.TryGetValue(side, out var named))
            return named;

        return CellBorder is WordBorder style && style != WordBorder.None
            ? new SideBorder(style, CellBorderColor)
            : default;
    }

    /// <summary>The four sides a cell has.</summary>
    private static readonly WordBorderSide[] CellSides =
    [
        WordBorderSide.Top,
        WordBorderSide.Left,
        WordBorderSide.Bottom,
        WordBorderSide.Right,
    ];

    /// <summary>The same four sides as a mask, so a side a cell does not have is rejected.</summary>
    private const WordBorderSide CellEdges =
        WordBorderSide.Top | WordBorderSide.Left | WordBorderSide.Bottom | WordBorderSide.Right;

    /// <summary>Text color for this cell's content. Null falls back to the run default (black).</summary>
    public WordColor? Color { get; set; }

    /// <summary>Vertical alignment within the cell.</summary>
    public WordVerticalAlignment? VerticalAlignment { get; set; }

    /// <summary>Number of columns this cell spans (default 1).</summary>
    public int ColSpan { get; set; } = 1;

    /// <summary>Nested elements inside this cell (paragraphs, images, sub-tables, etc.).
    /// When populated, these override the single <see cref="Text"/> property for rendering.</summary>
    public List<WordElement> Elements { get; } = new();

    /// <summary>Creates a cell with the given text and returns it for chaining.</summary>
    public WordCell(string text) => Text = text ?? string.Empty;
}
