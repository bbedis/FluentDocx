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

    internal WordCell(string text)
    {
        Text = text;
    }
}
