namespace FluentDocx.Model;

/// <summary>
/// A document watermark configuration. Text is centered and rotated across every page.
/// </summary>
public sealed class WordWatermark
{
    private string _text = string.Empty;

    /// <summary>The displayed text. Default: empty (no visible watermark).</summary>
    public string Text
    {
        get => _text;
        set => _text = value ?? string.Empty;
    }

    /// <summary>The text color. Default: gray.</summary>
    public WordColor? Color { get; set; }

    /// <summary>The font size in points. Default: 42.</summary>
    public double FontSize { get; set; } = 42;
}
