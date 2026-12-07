using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Shared run-level formatting helpers used by <see cref="OpenXmlDocxSerializer"/>:
/// the points→half-points conversion for <c>w:sz</c> and the four-script <c>w:rFonts</c>
/// mapping. Centralising them removes the duplication that previously lived inline in the
/// styles, paragraph, and run builders. (The PDF exporter uses its own point/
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
    /// Appends run-level formatting to <paramref name="target"/> in the order
    /// <c>CT_RPr</c> requires: <c>w:rFonts</c>, <c>w:b</c>, <c>w:i</c>, <c>w:color</c>,
    /// <c>w:sz</c>.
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
        bool bold,
        bool italic,
        double? fontSize,
        string? fontName,
        WordColor? color)
    {
        if (!string.IsNullOrEmpty(fontName))
            target.AppendChild(BuildRunFonts(fontName));

        if (bold)
            target.AppendChild(new Bold());

        if (italic)
            target.AppendChild(new Italic());

        if (color is WordColor ink)
            target.AppendChild(new Color { Val = ink.Hex });

        if (fontSize is double size)
            target.AppendChild(new FontSize { Val = FontSizeHalfPoints(size) });
    }
}
