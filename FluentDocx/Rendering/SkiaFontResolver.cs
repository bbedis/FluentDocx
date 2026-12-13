using System.Collections.Concurrent;
using SkiaSharp;
using SkiaSharp.HarfBuzz;

namespace FluentDocx.Rendering;

/// <summary>
/// Resolves a font spec's family, bold and italic to an <see cref="SKTypeface"/>,
/// cached per spec: a document that repeats "Arial bold 12" a thousand times resolves
/// it once.
/// </summary>
/// <remarks>
/// <para>
/// The resolution follows the plan's chain: a strict <c>MatchFamily</c> first — it
/// returns null when the family is not installed — and, failing that, the installed
/// families whose metrics sit close to the common document families. Every answer is
/// checked against the request before it is accepted: a manager answers a family that
/// lacks the emphasis with its closest face rather than null, so an unchecked answer
/// is how a document's italics arrive upright. When nothing installed carries the
/// face, the closest one is kept and the substitution recorded, like the substitution
/// tables Aspose ships internally.
/// </para>
/// <para>
/// Size is deliberately <em>not</em> part of the key: it is applied per draw through
/// <see cref="SKFont.Size"/>, so one cached typeface serves every size of a family.
/// </para>
/// </remarks>
internal sealed class SkiaFontResolver : IDisposable
{
    private readonly ConcurrentDictionary<FontKey, SKTypeface> _cache = new();
    private readonly ConcurrentDictionary<SKTypeface, SKShaper> _shapers = new();
    private readonly ConcurrentDictionary<string, byte> _substitutions = new();
    private bool _disposed;

    /// <summary>
    /// The families that were asked for, not found, and substituted by Skia instead.
    /// Recorded, not surfaced — v1 keeps the substitution quiet.
    /// </summary>
    public IReadOnlyCollection<string> Substitutions => _substitutions.Keys.ToArray();

    /// <summary>Resolves the font <paramref name="spec"/> names.</summary>
    /// <param name="spec">The font spec whose family, bold and italic are resolved.</param>
    /// <returns>A typeface for the spec — never null.</returns>
    public SKTypeface Resolve(FontSpec spec) => Resolve(spec.FamilyName, spec.Bold, spec.Italic);

    /// <summary>
    /// Resolves a family, bold and italic to a typeface, cached per (family, bold,
    /// italic). A null or empty family resolves to the engine's default typeface.
    /// </summary>
    /// <param name="familyName">The requested family, or null for the default.</param>
    /// <param name="bold">Whether the face is bold.</param>
    /// <param name="italic">Whether the face is italic.</param>
    /// <returns>A typeface — never null.</returns>
    /// <exception cref="ObjectDisposedException">The resolver has been disposed.</exception>
    public SKTypeface Resolve(string? familyName, bool bold, bool italic)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);

        if (string.IsNullOrEmpty(familyName))
            return SKTypeface.Default;

        var key = new FontKey(familyName, bold, italic);
        return _cache.GetOrAdd(key, Create);
    }

    /// <summary>
    /// The shaping engine for a resolved typeface: HarfBuzz behind <see cref="SKShaper"/>,
    /// cached per typeface because a shaper is expensive to build and the resolver hands
    /// out one instance per face. The measurer shapes advances through it and the renderer
    /// draws shaped text through it, so the geometry and the ink come from one shaper.
    /// </summary>
    /// <param name="typeface">The face to shape for — one this resolver handed out.</param>
    /// <returns>The face's shaper — never null.</returns>
    /// <exception cref="ObjectDisposedException">The resolver has been disposed.</exception>
    public SKShaper Shaper(SKTypeface typeface)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        ArgumentNullException.ThrowIfNull(typeface);

        return _shapers.GetOrAdd(typeface, static face => new SKShaper(face));
    }

    /// <summary>
    /// The families tried, in order, when the one the document names is not installed:
    /// installed faces whose metrics sit close to the common document families, so a
    /// substitution keeps the page's proportions and — unlike a flat default — keeps
    /// the bold and italic the document states.
    /// </summary>
    private static readonly string[] FallbackFamilies =
    [
        "Carlito",      // Calibri's metric twin, where the machine has it
        "Arial",
        "Helvetica",
        "DejaVu Sans",
        "Liberation Sans",
        "Noto Sans",
    ];

    private SKTypeface Create(FontKey key)
    {
        var style = new SKFontStyle(
            key.Bold ? SKFontStyleWeight.Bold : SKFontStyleWeight.Normal,
            SKFontStyleWidth.Normal,
            key.Italic ? SKFontStyleSlant.Italic : SKFontStyleSlant.Upright);

        // The families this package ships, before the machine's: a bundled face is the
        // document's font wherever the render runs, so the system answers only for a
        // family the package does not carry (v7 §G.4).
        var bundled = BundledFonts.Match(key.FamilyName, key.Bold, key.Italic);
        if (bundled is not null)
            return bundled;

        // The family itself, and only when it answers with the face actually asked
        // for: a family that is installed but missing the emphasis answers with its
        // closest face instead of null, so accepting any answer is how a document's
        // italics arrive upright. A non-answer means the family is not installed.
        var matched = SKFontManager.Default.MatchFamily(key.FamilyName, style);
        if (IsFaceFor(matched, style))
            return matched;

        // The installed families whose metrics sit close to the common document
        // families, each accepted only for the face asked for — the substitution
        // keeps the bold and italic the document states.
        foreach (var fallback in FallbackFamilies)
        {
            var substituted = SKFontManager.Default.MatchFamily(fallback, style);
            if (IsFaceFor(substituted, style))
            {
                _substitutions[key.FamilyName] = 0;
                return substituted;
            }
        }

        // Nothing installed carries the face at all. The requested family's closest
        // face keeps the document's proportions where it is installed; a family
        // that is not installed at all gets Skia's own substitution inside
        // FromFamilyName. Either way the substitution is recorded, not silent.
        _substitutions[key.FamilyName] = 0;

        var closest = SKFontManager.Default.MatchFamily(
            key.FamilyName,
            new SKFontStyle(SKFontStyleWeight.Normal, SKFontStyleWidth.Normal, SKFontStyleSlant.Upright));
        return closest ?? SKTypeface.FromFamilyName(key.FamilyName, style);
    }

    /// <summary>
    /// Whether <paramref name="face"/> is the face the request named — same slant,
    /// same weight. A font manager answers a family that lacks the emphasis with its
    /// closest face rather than null, so the answer is checked against the request
    /// before it is accepted.
    /// </summary>
    /// <param name="face">The face the manager answered, or null.</param>
    /// <param name="style">The style the request named.</param>
    /// <returns>True when the face is the one asked for.</returns>
    private static bool IsFaceFor(SKTypeface? face, SKFontStyle style) =>
        face is not null &&
        face.FontStyle.Slant == style.Slant &&
        face.FontStyle.Weight == style.Weight;

    /// <summary>Disposes every cached typeface. Call once rendering is done.</summary>
    public void Dispose()
    {
        if (_disposed)
            return;

        _disposed = true;
        foreach (var shaper in _shapers.Values)
            shaper.Dispose();

        _shapers.Clear();

        foreach (var typeface in _cache.Values)
            typeface.Dispose();

        _cache.Clear();
    }

    /// <summary>One resolution key: a family and the two emphasis flags.</summary>
    /// <param name="FamilyName">The requested family.</param>
    /// <param name="Bold">Whether the face is bold.</param>
    /// <param name="Italic">Whether the face is italic.</param>
    private readonly record struct FontKey(string FamilyName, bool Bold, bool Italic);
}