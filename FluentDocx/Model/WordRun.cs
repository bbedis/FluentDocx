namespace FluentDocx.Model;

/// <summary>
/// Internal representation of a single run: one text span with its formatting.
/// A paragraph is a sequence of these when built through <see cref="WordRunBuilder"/>.
/// </summary>
internal sealed class WordRun
{
    public string Text { get; set; } = string.Empty;

    /// <summary>
    /// Whether this span is bold. <see langword="null"/> means the run did not say — the
    /// paragraph's <see cref="WordParagraph.Bold"/> then applies. It used to be a plain
    /// <see cref="bool"/>, which made "unset" indistinguishable from "not bold" and forced
    /// the serializers to guess which of the two a paragraph meant.
    /// </summary>
    public bool? Bold { get; set; }

    /// <summary>Whether this span is italic. <see langword="null"/> means the run did not say.</summary>
    public bool? Italic { get; set; }
    public double? FontSize { get; set; }
    public string? FontName { get; set; }
    public WordColor? Color { get; set; }

    public string? HyperlinkUrl { get; set; }

    internal WordRun(string text) => Text = text;
}
