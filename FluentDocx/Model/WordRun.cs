namespace FluentDocx.Model;

/// <summary>
/// Internal representation of a single run: one text span with its formatting.
/// A paragraph is a sequence of these when built through <see cref="WordRunBuilder"/>.
/// </summary>
internal sealed class WordRun
{
    public string Text { get; set; } = string.Empty;
    public bool Bold { get; set; }
    public bool Italic { get; set; }
    public double? FontSize { get; set; }
    public string? FontName { get; set; }
    public WordColor? Color { get; set; }

    public string? HyperlinkUrl { get; set; }

    internal WordRun(string text) => Text = text;
}
