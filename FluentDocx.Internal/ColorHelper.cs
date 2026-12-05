namespace FluentDocx.Internal;

/// <summary>
/// Color conversion utilities for Open XML and PDF rendering.
/// Converts between hex strings, RGB tuples, and ARGB integers.
/// </summary>
internal static class ColorHelper
{
    /// <summary>
    /// Parses a hex color string (e.g., "FF0000", "AARRGGBB", "#FF0000") to an ARGB integer.
    /// </summary>
    public static int ParseHexColor(string hexColor)
    {
        if (string.IsNullOrEmpty(hexColor))
            return 0;

        var color = hexColor.Trim();
        if (color.StartsWith("#"))
            color = color.Substring(1);

        // Handle 6-digit RGB (assume full opacity)
        if (color.Length == 6)
            color = "FF" + color;

        // Handle 8-digit ARGB
        if (color.Length == 8 && int.TryParse(color, System.Globalization.NumberStyles.HexNumber, null, out int argb))
            return argb;

        // Handle 6-digit RGB
        if (color.Length == 6 && int.TryParse(color, System.Globalization.NumberStyles.HexNumber, null, out int rgb))
            return unchecked((int)0xFF000000L) | rgb;

        throw new System.ArgumentException($"Invalid color format: {hexColor}", nameof(hexColor));
    }

    /// <summary>
    /// Formats an ARGB integer as a 6-digit hex string (RGB only, no alpha).
    /// </summary>
    public static string ToHexRgb(int argb)
    {
        var r = (argb >> 16) & 0xFF;
        var g = (argb >> 8) & 0xFF;
        var b = argb & 0xFF;
        return $"{r:X2}{g:X2}{b:X2}";
    }

    /// <summary>
    /// Formats an ARGB integer as an 8-digit hex string (AARRGGBB).
    /// </summary>
    public static string ToHexArgb(int argb)
    {
        return $"{argb:X8}";
    }

    /// <summary>
    /// Extracts the red component from an ARGB integer.
    /// </summary>
    public static byte Red(int argb) => (byte)((argb >> 16) & 0xFF);

    /// <summary>
    /// Extracts the green component from an ARGB integer.
    /// </summary>
    public static byte Green(int argb) => (byte)((argb >> 8) & 0xFF);

    /// <summary>
    /// Extracts the blue component from an ARGB integer.
    /// </summary>
    public static byte Blue(int argb) => (byte)(argb & 0xFF);

    /// <summary>
    /// Extracts the alpha component from an ARGB integer.
    /// </summary>
    public static byte Alpha(int argb) => (byte)((argb >> 24) & 0xFF);
}
