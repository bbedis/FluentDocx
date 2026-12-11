using System.Collections.Concurrent;
using SkiaSharp;

namespace FluentDocx.Rendering;

/// <summary>
/// The <see cref="ITextMeasurer"/> over Skia: advances from <see cref="SKFont.MeasureText"/>,
/// vertical metrics from <see cref="SKFont.GetFontMetrics"/>. This is the one place the
/// layout engine's numbers come from a real text engine.
/// </summary>
/// <remarks>
/// <para>
/// The advance is the <b>shaped</b> width: the text goes through HarfBuzz
/// (<c>SkiaSharp.HarfBuzz</c>'s <see cref="SKShaper"/>), so kerning and ligatures enter
/// it — <c>SKFont.MeasureText</c> does not shape, and the face's own kern table is not
/// consulted by the draw path either. The renderer draws through the same shaper, so a
/// fragment's laid-out advance and its ink are the same numbers.
/// </para>
/// <para>
/// Tracking is added per character on top — SkiaSharp 4.x exposes no letter-spacing knob
/// on either <see cref="SKFont"/> or <see cref="SKPaint"/>, so the advance is the shaped
/// text plus the tracking times the character count. The layout engine measures through
/// this same seam, so wrapping stays correct under tracking.
/// </para>
/// <para>
/// Skia reports the ascent as a negative distance (its y axis grows downward); the
/// layout engine wants positive ones, so the sign is flipped here and nowhere else.
/// </para>
/// </remarks>
internal sealed class SkiaTextMeasurer : ITextMeasurer
{
    private readonly SkiaFontResolver _resolver;
    private readonly ConcurrentDictionary<FontSpec, VerticalMetrics> _metrics = new();

    /// <summary>Creates a measurer that resolves fonts through <paramref name="resolver"/>.</summary>
    /// <param name="resolver">The font resolver to measure against.</param>
    /// <exception cref="ArgumentNullException"><paramref name="resolver"/> is null.</exception>
    public SkiaTextMeasurer(SkiaFontResolver resolver)
    {
        ArgumentNullException.ThrowIfNull(resolver);
        _resolver = resolver;
    }

    /// <inheritdoc/>
    public double MeasureWidth(FontSpec spec, string text)
    {
        if (string.IsNullOrEmpty(text))
            return 0;

        var typeface = _resolver.Resolve(spec);
        using var font = new SKFont(typeface, (float)spec.SizePt);

        // The shaped advance: HarfBuzz places the glyphs, so kerning and ligatures
        // enter the width — the same shaping engine Aspose.Words bundles behind its
        // layout seam. The renderer draws the same text through the same shaper, so
        // the geometry and the ink agree to the glyph.
        double measured = _resolver.Shaper(typeface).Shape(text, 0, 0, font).Width;

        // One tracking step per character, trailing included — the same reading the
        // deterministic test measurer uses, so the two agree on what tracking costs.
        return measured + spec.Tracking * text.Length;
    }

    /// <inheritdoc/>
    public double MeasureAscent(FontSpec spec) => MetricsFor(spec).Ascent;

    /// <inheritdoc/>
    public double MeasureDescent(FontSpec spec) => MetricsFor(spec).Descent;

    /// <inheritdoc/>
    public double MeasureLineHeight(FontSpec spec) => MetricsFor(spec).LineHeight;

    private VerticalMetrics MetricsFor(FontSpec spec) =>
        _metrics.GetOrAdd(spec, MetricsOf);

    private VerticalMetrics MetricsOf(FontSpec spec)
    {
        var typeface = _resolver.Resolve(spec);
        using var font = new SKFont(typeface, (float)spec.SizePt);
        font.GetFontMetrics(out var metrics);

        // Skia's ascent is negative (up); the layout engine's is positive.
        return new VerticalMetrics(-metrics.Ascent, metrics.Descent, metrics.Leading);
    }

    /// <summary>
    /// A face's vertical metrics, in points, all positive. The leading is the line gap
    /// Word's single spacing carries between lines; SkiaSharp 4.x reports it, so the
    /// single-spaced line height is the full three — not ascent plus descent alone.
    /// </summary>
    /// <param name="Ascent">The distance above the baseline.</param>
    /// <param name="Descent">The distance below the baseline.</param>
    /// <param name="Leading">The line gap, zero for a face that states none.</param>
    private readonly record struct VerticalMetrics(double Ascent, double Descent, double Leading)
    {
        /// <summary>The single-spaced line height: the three metrics together.</summary>
        public double LineHeight => Ascent + Descent + Leading;
    }
}