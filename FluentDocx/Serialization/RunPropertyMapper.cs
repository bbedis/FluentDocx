using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// The run formatting one serializer call must emit, after the run's own
/// statements have been resolved against the paragraph's. One record instead of
/// a growing parameter list: every caller builds the same shape and the mapper
/// owns the one job of turning it into OOXML.
/// </summary>
internal sealed record RunFormatting
{
    public bool Bold { get; init; }
    public bool Italic { get; init; }

    // The complex-script halves of the two above: w:bCs and w:iCs.
    public bool BoldCs { get; init; }
    public bool ItalicCs { get; init; }
    public bool Underline { get; init; }
    public bool Strike { get; init; }
    public double? FontSize { get; init; }
    public double? FontSizeCs { get; init; }
    public string? Language { get; init; }
    public string? FontName { get; init; }
    public WordColor? Color { get; init; }
    public WordHighlight? Highlight { get; init; }
    public WordVerticalTextAlignment? VerticalText { get; init; }
    public double? CharacterSpacing { get; init; }
    public WordUnderline? UnderlineStyle { get; init; }

    // --- Run decorations (D4.1) ---
    public bool AllCaps { get; init; }
    public bool SmallCaps { get; init; }
    public bool DoubleStrike { get; init; }
    public bool Emboss { get; init; }
    public bool Imprint { get; init; }
    public bool Hidden { get; init; }
    public bool WebHidden { get; init; }
    public bool NoProof { get; init; }
    public bool Outline { get; init; }
    public bool Shadow { get; init; }
    public bool RightToLeft { get; init; }
    public bool ComplexScript { get; init; }
    public bool SpecVanish { get; init; }
    public bool SnapToGrid { get; init; }
}

/// <summary>
/// Shared run-level formatting helpers used by <see cref="OpenXmlDocxSerializer"/>:
/// the points→half-points conversion for <c>w:sz</c>, the four-script <c>w:rFonts</c>
/// mapping, and the resolution of a run against its paragraph. Centralising them
/// removes the duplication that previously lived inline in the styles, paragraph,
/// and run builders. (The PDF exporter uses its own point/
/// <c>FontFamily</c> units, so it does not consume this helper.)
/// </summary>
/// <remarks>
/// Internal to the assembly and placed in the folder matching its namespace. It used to
/// live in a <c>FluentDocx/Internal/</c> folder declaring <c>namespace FluentDocx.Internal</c>,
/// which collided with the (since deleted) <c>FluentDocx.Internal</c> project of the same
/// name — so <c>using FluentDocx.Internal;</c> resolved to a different assembly depending on
/// which file wrote it.
/// </remarks>
internal static class RunPropertyMapper
{
    /// <summary>Converts points to half-points string used by Open XML SDK (w:sz).</summary>
    public static string FontSizeHalfPoints(double pts) => ((int)Math.Round(pts * 2)).ToString();

    /// <summary>Emits w:rFonts with all four script families.</summary>
    public static RunFonts BuildRunFonts(string fontName) => new()
    {
        Ascii = fontName,
        HighAnsi = fontName,
        EastAsia = fontName,
        ComplexScript = fontName,
    };

    /// <summary>
    /// Resolves one run against the paragraph it belongs to: the paragraph is the
    /// baseline and a run refines whatever it states. A run that did not say has
    /// <see langword="null"/> and takes the paragraph's answer — which is why every
    /// run property is nullable and "unset" is never confused with "off".
    /// </summary>
    public static RunFormatting Resolve(WordRun run, WordParagraph paragraph) => new()
    {
        Bold = (run.Bold ?? paragraph.Bold) is true,
        Italic = (run.Italic ?? paragraph.Italic) is true,
        BoldCs = run.BoldComplexScript is true,
        ItalicCs = run.ItalicComplexScript is true,
        Underline = (run.Underline ?? paragraph.Underline) is true,
        Strike = (run.Strike ?? paragraph.Strike) is true,
        FontSize = run.FontSize ?? paragraph.FontSize,
        FontSizeCs = run.FontSizeCs,
        Language = run.Language,
        FontName = string.IsNullOrEmpty(run.FontName) ? paragraph.FontName : run.FontName,
        Color = run.Color ?? paragraph.Color,
        Highlight = run.Highlight ?? paragraph.Highlight,
        VerticalText = run.VerticalText ?? paragraph.VerticalText,
        CharacterSpacing = run.CharacterSpacing ?? paragraph.CharacterSpacing,
        UnderlineStyle = run.UnderlineStyle ?? paragraph.UnderlineStyle,
        AllCaps = (run.AllCaps ?? paragraph.AllCaps) is true,
        SmallCaps = (run.SmallCaps ?? paragraph.SmallCaps) is true,
        DoubleStrike = (run.DoubleStrike ?? paragraph.DoubleStrike) is true,
        Emboss = (run.Emboss ?? paragraph.Emboss) is true,
        Imprint = (run.Imprint ?? paragraph.Imprint) is true,
        Hidden = (run.Hidden ?? paragraph.Hidden) is true,
        WebHidden = (run.WebHidden ?? paragraph.WebHidden) is true,
        NoProof = (run.NoProof ?? paragraph.NoProof) is true,
        Outline = (run.Outline ?? paragraph.Outline) is true,
        Shadow = (run.Shadow ?? paragraph.Shadow) is true,
        RightToLeft = (run.RightToLeft ?? paragraph.RightToLeft) is true,
        ComplexScript = (run.ComplexScript ?? paragraph.ComplexScript) is true,
        SpecVanish = (run.SpecVanish ?? paragraph.SpecVanish) is true,
        SnapToGrid = (run.SnapToGrid ?? paragraph.SnapToGrid) is true,
    };

    /// <summary>
    /// Resolves one run with no paragraph beneath it — a list item's runs are resolved
    /// this way. The item carries the numbering and the indent rather than the formatting,
    /// so the run's own statements are the whole answer and nothing is inherited from a
    /// paragraph. Deliberately not the paragraph overload with nulls folded in: there,
    /// "the run said false" overrides the paragraph, and here there is no paragraph to
    /// override, so the two would drift if they shared a body.
    /// </summary>
    /// <param name="run">The run to resolve.</param>
    /// <returns>The settled formatting.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="run"/> is null.</exception>
    public static RunFormatting Resolve(WordRun run)
    {
        ArgumentNullException.ThrowIfNull(run);

        return new RunFormatting
        {
            Bold = run.Bold is true,
            Italic = run.Italic is true,
            BoldCs = run.BoldComplexScript is true,
            ItalicCs = run.ItalicComplexScript is true,
            Underline = run.Underline is true,
            Strike = run.Strike is true,
            FontSize = run.FontSize,
            FontSizeCs = run.FontSizeCs,
            Language = run.Language,
            FontName = run.FontName,
            Color = run.Color,
            Highlight = run.Highlight,
            VerticalText = run.VerticalText,
            CharacterSpacing = run.CharacterSpacing,
            UnderlineStyle = run.UnderlineStyle,
            AllCaps = run.AllCaps is true,
            SmallCaps = run.SmallCaps is true,
            DoubleStrike = run.DoubleStrike is true,
            Emboss = run.Emboss is true,
            Imprint = run.Imprint is true,
            Hidden = run.Hidden is true,
            WebHidden = run.WebHidden is true,
            NoProof = run.NoProof is true,
            Outline = run.Outline is true,
            Shadow = run.Shadow is true,
            RightToLeft = run.RightToLeft is true,
            ComplexScript = run.ComplexScript is true,
            SpecVanish = run.SpecVanish is true,
            SnapToGrid = run.SnapToGrid is true,
        };
    }

    /// <summary>
    /// Appends run-level formatting to <paramref name="target"/> in the order
    /// <c>CT_RPr</c> requires: <c>w:rFonts</c>, <c>w:b</c>, <c>w:i</c>,
    /// <c>w:caps</c>, <c>w:smallCaps</c>, <c>w:strike</c>, <c>w:dstrike</c>,
    /// <c>w:outline</c>, <c>w:shadow</c>, <c>w:emboss</c>, <c>w:imprint</c>,
    /// <c>w:noProof</c>, <c>w:snapToGrid</c>, <c>w:vanish</c>, <c>w:webHidden</c>,
    /// <c>w:color</c>, <c>w:spacing</c>, <c>w:sz</c>, <c>w:highlight</c>,
    /// <c>w:u</c>, <c>w:vertAlign</c>, <c>w:rtl</c>, <c>w:cs</c>,
    /// <c>w:specVanish</c>.
    /// </summary>
    /// <remarks>
    /// <para>
    /// <c>CT_RPr</c> is a sequence, so a child appended out of order makes a document the
    /// schema rejects. Word opens it anyway, and so did the tests — which is why the order
    /// is written down here rather than left to whoever edits a call site next.
    /// </para>
    /// <para>
    /// One helper serves the three places that build run properties: a style's, a
    /// paragraph's runs and a cell's runs. They each appended in their own order, and none
    /// of them matched the schema.
    /// </para>
    /// </remarks>
    public static void AppendRunFormatting(
        OpenXmlCompositeElement target,
        RunFormatting formatting)
    {
        if (!string.IsNullOrEmpty(formatting.FontName))
            target.AppendChild(BuildRunFonts(formatting.FontName));

        if (formatting.Bold)
            target.AppendChild(new Bold());

        // CT_RPr places w:bCs right after w:b and w:iCs right after w:i.
        if (formatting.BoldCs)
            target.AppendChild(new BoldComplexScript());

        if (formatting.Italic)
            target.AppendChild(new Italic());

        if (formatting.ItalicCs)
            target.AppendChild(new ItalicComplexScript());

        if (formatting.AllCaps)
            target.AppendChild(new Caps());

        if (formatting.SmallCaps)
            target.AppendChild(new SmallCaps());

        if (formatting.Strike)
            target.AppendChild(new Strike());

        if (formatting.DoubleStrike)
            target.AppendChild(new DoubleStrike());

        if (formatting.Outline)
            target.AppendChild(new Outline());

        if (formatting.Shadow)
            target.AppendChild(new Shadow());

        if (formatting.Emboss)
            target.AppendChild(new Emboss());

        if (formatting.Imprint)
            target.AppendChild(new Imprint());

        if (formatting.NoProof)
            target.AppendChild(new NoProof());

        if (formatting.SnapToGrid)
            target.AppendChild(new SnapToGrid());

        if (formatting.Hidden)
            target.AppendChild(new Vanish());

        if (formatting.WebHidden)
            target.AppendChild(new WebHidden());

        if (formatting.Color is WordColor ink)
            target.AppendChild(new Color { Val = ink.Hex });

        // Character spacing is twentieths of a point (twips), like the rest of the
        // model's lengths once emitted; the model states it in points.
        if (formatting.CharacterSpacing is double spacing)
            target.AppendChild(new Spacing { Val = (int)Math.Round(spacing * 20) });

        if (formatting.FontSize is double size)
            target.AppendChild(new FontSize { Val = FontSizeHalfPoints(size) });

        // CT_RPr places w:szCs right after w:sz — the complex-script size a run
        // states beside its main size, read at load so it survives the round trip.
        if (formatting.FontSizeCs is double sizeCs)
            target.AppendChild(new FontSizeComplexScript { Val = FontSizeHalfPoints(sizeCs) });

        if (formatting.Highlight is WordHighlight highlight)
            target.AppendChild(new Highlight { Val = ToHighlightColor(highlight) });

        // A stated underline style wins; otherwise a stated Underline means single.
        // None is a style like any other — it clears an inherited line.
        if (formatting.UnderlineStyle is WordUnderline style)
            target.AppendChild(new Underline { Val = ToUnderline(style) });
        else if (formatting.Underline)
            target.AppendChild(new Underline { Val = UnderlineValues.Single });

        if (formatting.VerticalText is WordVerticalTextAlignment vertical
            && vertical != WordVerticalTextAlignment.Normal)
        {
            target.AppendChild(new VerticalTextAlignment { Val = ToVerticalPosition(vertical) });
        }

        if (formatting.RightToLeft)
            target.AppendChild(new RightToLeftText());

        if (formatting.ComplexScript)
            target.AppendChild(new ComplexScript());

        // CT_RPr places w:lang after w:cs and before w:specVanish — the proofing
        // language a run states, read at load so it survives the round trip.
        if (!string.IsNullOrEmpty(formatting.Language))
            target.AppendChild(new Languages { Val = formatting.Language });

        if (formatting.SpecVanish)
            target.AppendChild(new SpecVanish());
    }

    /// <summary>Maps the model's underline style onto <c>w:u</c>'s enumeration.</summary>
    private static UnderlineValues ToUnderline(WordUnderline style) => style switch
    {
        WordUnderline.None => UnderlineValues.None,
        WordUnderline.Single => UnderlineValues.Single,
        WordUnderline.Words => UnderlineValues.Words,
        WordUnderline.Double => UnderlineValues.Double,
        WordUnderline.Dotted => UnderlineValues.Dotted,
        WordUnderline.DottedHeavy => UnderlineValues.DottedHeavy,
        WordUnderline.DashedHeavy => UnderlineValues.DashedHeavy,
        WordUnderline.DashLong => UnderlineValues.DashLong,
        WordUnderline.DashLongHeavy => UnderlineValues.DashLongHeavy,
        WordUnderline.Wave => UnderlineValues.Wave,
        WordUnderline.WavyHeavy => UnderlineValues.WavyHeavy,
        WordUnderline.WavyDouble => UnderlineValues.WavyDouble,
        WordUnderline.Thick => UnderlineValues.Thick,
        WordUnderline.Dash => UnderlineValues.Dash,
        WordUnderline.DotDash => UnderlineValues.DotDash,
        WordUnderline.DotDotDash => UnderlineValues.DotDotDash,
        WordUnderline.DashDotHeavy => UnderlineValues.DashDotHeavy,
        WordUnderline.DashDotDotHeavy => UnderlineValues.DashDotDotHeavy,
        _ => UnderlineValues.Single,
    };

    /// <summary>Maps the model's highlight onto <c>w:highlight</c>'s enumeration.</summary>
    private static HighlightColorValues ToHighlightColor(WordHighlight highlight) => highlight switch
    {
        WordHighlight.Black => HighlightColorValues.Black,
        WordHighlight.Blue => HighlightColorValues.Blue,
        WordHighlight.Cyan => HighlightColorValues.Cyan,
        WordHighlight.DarkBlue => HighlightColorValues.DarkBlue,
        WordHighlight.DarkCyan => HighlightColorValues.DarkCyan,
        WordHighlight.DarkGreen => HighlightColorValues.DarkGreen,
        WordHighlight.DarkMagenta => HighlightColorValues.DarkMagenta,
        WordHighlight.DarkRed => HighlightColorValues.DarkRed,
        WordHighlight.DarkYellow => HighlightColorValues.DarkYellow,
        WordHighlight.Green => HighlightColorValues.Green,
        WordHighlight.LightGray => HighlightColorValues.LightGray,
        WordHighlight.Magenta => HighlightColorValues.Magenta,
        WordHighlight.Red => HighlightColorValues.Red,
        WordHighlight.White => HighlightColorValues.White,
        WordHighlight.Yellow => HighlightColorValues.Yellow,
        _ => HighlightColorValues.Yellow,
    };

    /// <summary>Maps the model's run position onto <c>w:vertAlign</c>'s enumeration.</summary>
    private static VerticalPositionValues ToVerticalPosition(WordVerticalTextAlignment vertical) => vertical switch
    {
        WordVerticalTextAlignment.Subscript => VerticalPositionValues.Subscript,
        WordVerticalTextAlignment.Superscript => VerticalPositionValues.Superscript,
        _ => VerticalPositionValues.Baseline,
    };
}