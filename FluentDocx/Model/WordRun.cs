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

    /// <summary>
    /// The complex-script size in points (<c>w:szCs</c>), the size Word gives the
    /// run's complex-script text — read at load and written back, so a document
    /// that states one keeps it. <see langword="null"/> means the run did not say.
    /// </summary>
    public double? FontSizeCs { get; set; }

    /// <summary>
    /// The proofing language the run states (<c>w:lang</c>, e.g. <c>en-US</c>), read
    /// at load and written back. <see langword="null"/> means the run did not say;
    /// the document's default language then applies.
    /// </summary>
    public string? Language { get; set; }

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

    /// <summary>
    /// The underline style, refining <see cref="Underline"/>. <see langword="null"/>
    /// means the run did not say — a stated <see cref="Underline"/> then means
    /// <see cref="WordUnderline.Single"/>.
    /// </summary>
    public WordUnderline? UnderlineStyle { get; set; }

    // --- Run decorations (D4.1) ---
    // Each is a presence flag: null means "the run did not say", so the paragraph
    // answers. They mirror the OOXML run properties python-docx carries.

    /// <summary>Whether the text is all capitals (<c>w:caps</c>).</summary>
    public bool? AllCaps { get; set; }

    /// <summary>Whether the text is small capitals (<c>w:smallCaps</c>).</summary>
    public bool? SmallCaps { get; set; }

    /// <summary>Whether the text is double-struck (<c>w:dstrike</c>).</summary>
    public bool? DoubleStrike { get; set; }

    /// <summary>Whether the text is embossed (<c>w:emboss</c>).</summary>
    public bool? Emboss { get; set; }

    /// <summary>Whether the text is imprinted (<c>w:imprint</c>).</summary>
    public bool? Imprint { get; set; }

    /// <summary>Whether the text is hidden (<c>w:vanish</c>).</summary>
    public bool? Hidden { get; set; }

    /// <summary>Whether the text is hidden on the web (<c>w:webHidden</c>).</summary>
    public bool? WebHidden { get; set; }

    /// <summary>Whether spell-check is turned off for the text (<c>w:noProof</c>).</summary>
    public bool? NoProof { get; set; }

    /// <summary>Whether the text is displayed as an outline (<c>w:outline</c>).</summary>
    public bool? Outline { get; set; }

    /// <summary>Whether the text is displayed with a shadow (<c>w:shadow</c>).</summary>
    public bool? Shadow { get; set; }

    /// <summary>Whether the text runs right-to-left (<c>w:rtl</c>).</summary>
    public bool? RightToLeft { get; set; }

    /// <summary>Whether the text is complex-script (<c>w:cs</c>).</summary>
    public bool? ComplexScript { get; set; }

    /// <summary>
    /// Whether the text is bold in a complex script (<c>w:bCs</c>), or
    /// <see langword="null"/> when the run did not say.
    /// </summary>
    /// <remarks>
    /// <c>w:bCs</c> is the complex-script half of <c>w:b</c>: the weight a right-to-left
    /// script takes while <c>w:cs</c> is on. Word writes it beside every bold run of a
    /// document that has ever held one, and a round trip that dropped it lost the
    /// statement for every such run.
    /// </remarks>
    public bool? BoldComplexScript { get; set; }

    /// <summary>
    /// Whether the text is italic in a complex script (<c>w:iCs</c>), or
    /// <see langword="null"/> when the run did not say. Reads with
    /// <see cref="BoldComplexScript"/>.
    /// </summary>
    public bool? ItalicComplexScript { get; set; }

    /// <summary>Whether the text never prints (<c>w:specVanish</c>).</summary>
    public bool? SpecVanish { get; set; }

    /// <summary>Whether the text snaps to the document grid (<c>w:snapToGrid</c>).</summary>
    public bool? SnapToGrid { get; set; }

    internal WordRun(string text) => Text = text;

    /// <summary>
    /// Whether this run states any formatting at all. One place owns the answer,
    /// so the builder's flush and any future consumer agree on what "stated" means.
    /// </summary>
    internal bool HasFormatting =>
        Bold.HasValue || Italic.HasValue || FontSize.HasValue ||
        FontSizeCs.HasValue || Language is not null ||
        FontName is not null || Color is not null || HyperlinkUrl is not null ||
        Underline.HasValue || Strike.HasValue || VerticalText.HasValue ||
        Highlight.HasValue || CharacterSpacing.HasValue || UnderlineStyle.HasValue ||
        AllCaps.HasValue || SmallCaps.HasValue || DoubleStrike.HasValue ||
        Emboss.HasValue || Imprint.HasValue || Hidden.HasValue ||
        WebHidden.HasValue || NoProof.HasValue || Outline.HasValue ||
        Shadow.HasValue || RightToLeft.HasValue || ComplexScript.HasValue ||
        BoldComplexScript.HasValue || ItalicComplexScript.HasValue ||
        SpecVanish.HasValue || SnapToGrid.HasValue;

    /// <summary>
    /// Copies every formatting value <paramref name="source"/> states onto this run.
    /// Values the source did not state are left alone — "unset" is not "off".
    /// </summary>
    internal void ApplyFormattingFrom(WordRun source)
    {
        if (source.Bold.HasValue)           Bold = source.Bold;
        if (source.Italic.HasValue)         Italic = source.Italic;
        if (source.FontSize.HasValue)       FontSize = source.FontSize;
        if (source.FontSizeCs.HasValue)     FontSizeCs = source.FontSizeCs;
        if (source.Language is not null)    Language = source.Language;
        if (source.FontName is not null)    FontName = source.FontName;
        if (source.Color is not null)       Color = source.Color;
        if (source.HyperlinkUrl is not null) HyperlinkUrl = source.HyperlinkUrl;
        if (source.Underline.HasValue)      Underline = source.Underline;
        if (source.Strike.HasValue)         Strike = source.Strike;
        if (source.VerticalText.HasValue)   VerticalText = source.VerticalText;
        if (source.Highlight is not null)   Highlight = source.Highlight;
        if (source.CharacterSpacing.HasValue) CharacterSpacing = source.CharacterSpacing;
        if (source.UnderlineStyle.HasValue) UnderlineStyle = source.UnderlineStyle;
        if (source.AllCaps.HasValue)        AllCaps = source.AllCaps;
        if (source.SmallCaps.HasValue)      SmallCaps = source.SmallCaps;
        if (source.DoubleStrike.HasValue)   DoubleStrike = source.DoubleStrike;
        if (source.Emboss.HasValue)         Emboss = source.Emboss;
        if (source.Imprint.HasValue)         Imprint = source.Imprint;
        if (source.Hidden.HasValue)          Hidden = source.Hidden;
        if (source.WebHidden.HasValue)       WebHidden = source.WebHidden;
        if (source.NoProof.HasValue)         NoProof = source.NoProof;
        if (source.Outline.HasValue)         Outline = source.Outline;
        if (source.Shadow.HasValue)          Shadow = source.Shadow;
        if (source.RightToLeft.HasValue)     RightToLeft = source.RightToLeft;
        if (source.ComplexScript.HasValue)   ComplexScript = source.ComplexScript;
        if (source.BoldComplexScript.HasValue) BoldComplexScript = source.BoldComplexScript;
        if (source.ItalicComplexScript.HasValue) ItalicComplexScript = source.ItalicComplexScript;
        if (source.SpecVanish.HasValue)      SpecVanish = source.SpecVanish;
        if (source.SnapToGrid.HasValue)      SnapToGrid = source.SnapToGrid;
    }

    /// <summary>A copy of this run carrying the same text and every formatting value.</summary>
    internal WordRun CloneWithFormatting()
    {
        var clone = new WordRun(Text)
        {
            Bold = Bold,
            Italic = Italic,
            FontSize = FontSize,
            FontSizeCs = FontSizeCs,
            Language = Language,
            FontName = FontName,
            Color = Color,
            HyperlinkUrl = HyperlinkUrl,
            Underline = Underline,
            Strike = Strike,
            VerticalText = VerticalText,
            Highlight = Highlight,
            CharacterSpacing = CharacterSpacing,
            UnderlineStyle = UnderlineStyle,
            AllCaps = AllCaps,
            SmallCaps = SmallCaps,
            DoubleStrike = DoubleStrike,
            Emboss = Emboss,
            Imprint = Imprint,
            Hidden = Hidden,
            WebHidden = WebHidden,
            NoProof = NoProof,
            Outline = Outline,
            Shadow = Shadow,
            RightToLeft = RightToLeft,
            ComplexScript = ComplexScript,
            BoldComplexScript = BoldComplexScript,
            ItalicComplexScript = ItalicComplexScript,
            SpecVanish = SpecVanish,
            SnapToGrid = SnapToGrid,
        };
        return clone;
    }
}
