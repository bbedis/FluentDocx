using DocumentFormat.OpenXml.Wordprocessing;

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
}
