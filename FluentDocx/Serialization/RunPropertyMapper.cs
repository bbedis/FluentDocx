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
    public bool Underline { get; init; }
    public bool Strike { get; init; }
    public double? FontSize { get; init; }
    public string? FontName { get; init; }
    public WordColor? Color { get; init; }
    public WordHighlight? Highlight { get; init; }
    public WordVerticalTextAlignment? VerticalText { get; init; }
    public double? CharacterSpacing { get; init; }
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
        Underline = (run.Underline ?? paragraph.Underline) is true,
        Strike = (run.Strike ?? paragraph.Strike) is true,
        FontSize = run.FontSize ?? paragraph.FontSize,
        FontName = string.IsNullOrEmpty(run.FontName) ? paragraph.FontName : run.FontName,
        Color = run.Color ?? paragraph.Color,
        Highlight = run.Highlight ?? paragraph.Highlight,
        VerticalText = run.VerticalText ?? paragraph.VerticalText,
        CharacterSpacing = run.CharacterSpacing ?? paragraph.CharacterSpacing,
    };

    /// <summary>
    /// Appends run-level formatting to <paramref name="target"/> in the order
    /// <c>CT_RPr</c> requires: <c>w:rFonts</c>, <c>w:b</c>, <c>w:i</c>,
    /// <c>w:strike</c>, <c>w:color</c>, <c>w:spacing</c>, <c>w:sz</c>,
    /// <c>w:highlight</c>, <c>w:u</c>, <c>w:vertAlign</c>.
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

        if (formatting.Italic)
            target.AppendChild(new Italic());

        if (formatting.Strike)
            target.AppendChild(new Strike());

        if (formatting.Color is WordColor ink)
            target.AppendChild(new Color { Val = ink.Hex });

        // Character spacing is twentieths of a point (twips), like the rest of the
        // model's lengths once emitted; the model states it in points.
        if (formatting.CharacterSpacing is double spacing)
            target.AppendChild(new Spacing { Val = (int)Math.Round(spacing * 20) });

        if (formatting.FontSize is double size)
            target.AppendChild(new FontSize { Val = FontSizeHalfPoints(size) });

        if (formatting.Highlight is WordHighlight highlight)
            target.AppendChild(new Highlight { Val = ToHighlightColor(highlight) });

        if (formatting.Underline)
            target.AppendChild(new Underline { Val = UnderlineValues.Single });

        if (formatting.VerticalText is WordVerticalTextAlignment vertical
            && vertical != WordVerticalTextAlignment.Normal)
        {
            target.AppendChild(new VerticalTextAlignment { Val = ToVerticalPosition(vertical) });
        }
    }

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