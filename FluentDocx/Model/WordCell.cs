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

    /// <summary>Vertical alignment within the cell.</summary>
    public WordVerticalAlignment? VerticalAlignment { get; set; }

    /// <summary>Number of columns this cell spans (default 1).</summary>
    public int ColSpan { get; set; } = 1;

    internal WordCell(string text)
    {
        Text = text;
    }
}
