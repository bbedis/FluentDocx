namespace FluentDocx.Model;

/// <summary>
/// A single cell in a <see cref="WordRow"/>.
/// </summary>
public sealed class WordCell
{
    /// <summary>The cell text. Never null; an empty string is a valid (empty) cell.</summary>
    public string Text { get; set; } = string.Empty;

    /// <summary>Whether the cell text is bold.</summary>
    public bool Bold { get; set; }

    /// <summary>Shading fill color. null = no shading.</summary>
    public WordColor? ShadeColor { get; set; }

    /// <summary>Per-cell border style (overrides table-level borders when not None).</summary>
    public WordBorder? CellBorder { get; set; }

    /// <summary>Per-cell border color (used when CellBorder is not null and not None).</summary>
    public WordColor? CellBorderColor { get; set; }

    /// <summary>Text color for the cell. null = default black.</summary>
    public WordColor? CellColor { get; set; }

    /// <summary>Vertical alignment within the cell.</summary>
    public WordVerticalAlignment? VerticalAlignment { get; set; }

    /// <summary>Number of columns this cell spans (default 1).</summary>
    public int ColSpan { get; set; } = 1;

    internal WordCell(string text)
    {
        Text = text;
    }
}
