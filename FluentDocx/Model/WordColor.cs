namespace FluentDocx.Model;

/// <summary>
/// An RGB colour. No <see cref="System.Drawing"/> dependency — the in-memory model
/// carries raw bytes so both serializers (DOCX and PDF) can translate independently.
/// </summary>
public sealed class WordColor
{
    /// <summary>Red component: 0–255.</summary>
    public byte R { get; }

    /// <summary>Green component: 0–255.</summary>
    public byte G { get; }

    /// <summary>Blue component: 0–255.</summary>
    public byte B { get; }

    /// <summary>Six-character hex string without # prefix (e.g. "FF0000").</summary>
    public string Hex => $"{R:X2}{G:X2}{B:X2}";

    private WordColor(byte r, byte g, byte b)
    {
        R = r; G = g; B = b;
    }

    /// <summary>Parses a 6-character hex colour. Optional leading # is stripped.</summary>
    public static WordColor FromHex(string hex) => FromHexInternal(hex);

    private static readonly System.Collections.Concurrent.ConcurrentDictionary<string, WordColor> _hexCache = new();

    private static WordColor FromHexInternal(string hex)
    {
        return _hexCache.GetOrAdd(hex, h =>
        {
            var clean = h.StartsWith('#') ? h.Substring(1) : h;
            if (clean.Length != 6)
                throw new System.ArgumentException("Hex colour must be 6 characters.", nameof(hex));
            return new WordColor(
                Convert.ToByte(clean[..2], 16),
                Convert.ToByte(clean[2..4], 16),
                Convert.ToByte(clean[4..6], 16));
        });
    }

    /// <summary>Creates a colour from RGB components.</summary>
    public static WordColor FromRgb(byte r, byte g, byte b) => new(r, g, b);

    // --- Named colours ---
    public static readonly WordColor Red      = new(255, 0, 0);
    public static readonly WordColor Blue     = new(0, 0, 255);
    public static readonly WordColor Green    = new(0, 128, 0);
    public static readonly WordColor Black    = new(0, 0, 0);
    public static readonly WordColor White    = new(255, 255, 255);
    public static readonly WordColor Gray     = new(128, 128, 128);
    public static readonly WordColor GrayLight = new(200, 200, 200);
    public static readonly WordColor GrayDark = new(64, 64, 64);
}
