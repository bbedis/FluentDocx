using DocumentFormat.OpenXml.Wordprocessing;

namespace FluentDocx.Internal;

/// <summary>
/// Shared run-level formatting helpers used by the <see cref="FluentDocx.Serialization.OpenXmlDocxSerializer"/>:
/// the points→half-points conversion for <c>w:sz</c> and the four-script <c>w:rFonts</c>
/// mapping. Centralising them removes the duplication that previously lived inline in the
/// styles, paragraph, and run builders. (The PDF exporter uses its own point/
/// <c>FontFamily</c> units, so it does not consume this helper.)
/// </summary>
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
