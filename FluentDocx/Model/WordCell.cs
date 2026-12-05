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
