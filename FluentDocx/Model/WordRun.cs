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

    /// <summary>
    /// Whether this span is underlined. <see langword="null"/> means the run did
    /// not say — the paragraph's <see cref="WordParagraph.Underline"/> then applies.
    /// </summary>
    public bool? Underline { get; set; }

    /// <summary>Whether this span is struck through. <see langword="null"/> means the run did not say.</summary>
    public bool? Strike { get; set; }

    /// <summary>
    /// Where the text sits relative to the line (sub/superscript).
    /// <see langword="null"/> means the run did not say.
    /// </summary>
    public WordVerticalTextAlignment? VerticalText { get; set; }

    /// <summary>The highlight colour. <see langword="null"/> means no highlight.</summary>
    public WordHighlight? Highlight { get; set; }

    /// <summary>
    /// Character spacing (letter tracking) in points, matching the model's unit
    /// convention. <see langword="null"/> means the run did not say.
    /// </summary>
    public double? CharacterSpacing { get; set; }

    internal WordRun(string text) => Text = text;

    /// <summary>
    /// Whether this run states any formatting at all. One place owns the answer,
    /// so the builder's flush and any future consumer agree on what "stated" means.
    /// </summary>
    internal bool HasFormatting =>
        Bold.HasValue || Italic.HasValue || FontSize.HasValue ||
        FontName is not null || Color is not null || HyperlinkUrl is not null ||
        Underline.HasValue || Strike.HasValue || VerticalText.HasValue ||
        Highlight.HasValue || CharacterSpacing.HasValue;

    /// <summary>
    /// Copies every formatting value <paramref name="source"/> states onto this run.
    /// Values the source did not state are left alone — "unset" is not "off".
    /// </summary>
    internal void ApplyFormattingFrom(WordRun source)
    {
        if (source.Bold.HasValue)           Bold = source.Bold;
        if (source.Italic.HasValue)         Italic = source.Italic;
        if (source.FontSize.HasValue)       FontSize = source.FontSize;
        if (source.FontName is not null)    FontName = source.FontName;
        if (source.Color is not null)       Color = source.Color;
        if (source.HyperlinkUrl is not null) HyperlinkUrl = source.HyperlinkUrl;
        if (source.Underline.HasValue)      Underline = source.Underline;
        if (source.Strike.HasValue)         Strike = source.Strike;
        if (source.VerticalText.HasValue)   VerticalText = source.VerticalText;
        if (source.Highlight is not null)   Highlight = source.Highlight;
        if (source.CharacterSpacing.HasValue) CharacterSpacing = source.CharacterSpacing;
    }

    /// <summary>A copy of this run carrying the same text and every formatting value.</summary>
    internal WordRun CloneWithFormatting()
    {
        var clone = new WordRun(Text)
        {
            Bold = Bold,
            Italic = Italic,
            FontSize = FontSize,
            FontName = FontName,
            Color = Color,
            HyperlinkUrl = HyperlinkUrl,
            Underline = Underline,
            Strike = Strike,
            VerticalText = VerticalText,
            Highlight = Highlight,
            CharacterSpacing = CharacterSpacing,
        };
        return clone;
    }
}
