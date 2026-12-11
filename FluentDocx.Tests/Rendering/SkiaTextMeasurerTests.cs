using FluentDocx.Rendering;
using SkiaSharp;

namespace FluentDocx.Tests.Rendering;

/// <summary>
/// The real measurer, exercised against the real text engine. These tests run where
/// SkiaSharp's native assets are installed (macOS and Windows — the platforms the
/// 4.159.0 package carries); the wrapping *rules* themselves are pinned exactly by
/// <see cref="TextLineLayoutTests"/> against the deterministic measurer, so what is
/// checked here is the seam, not the geometry.
/// </summary>
public sealed class SkiaTextMeasurerTests : IDisposable
{
    private readonly SkiaFontResolver _resolver = new();
    private readonly SkiaTextMeasurer _measurer;

    public SkiaTextMeasurerTests() => _measurer = new SkiaTextMeasurer(_resolver);

    public void Dispose() => _resolver.Dispose();

    private static FontSpec Spec(double size = 12, string? family = null, double tracking = 0) =>
        new(family, Bold: false, Italic: false, SizePt: size, Tracking: tracking);

    [Fact]
    public void Empty_text_measures_zero()
    {
        Assert.Equal(0, _measurer.MeasureWidth(Spec(), string.Empty));
    }

    [Fact]
    public void Text_measures_positive_and_grows_with_its_characters()
    {
        double one = _measurer.MeasureWidth(Spec(), "i");
        double three = _measurer.MeasureWidth(Spec(), "iii");

        Assert.True(one > 0);
        Assert.True(three > one);
    }

    [Fact]
    public void Tracking_widens_the_advance_by_its_step_per_character()
    {
        var plain = _measurer.MeasureWidth(Spec(tracking: 0), "abcd");
        var tracked = _measurer.MeasureWidth(Spec(tracking: 2), "abcd");

        Assert.Equal(plain + 8, tracked, precision: 6);
    }

    [Fact]
    public void A_kerned_pair_measures_narrower_than_its_characters()
    {
        // HarfBuzz shapes the pair: the kerned advance is the pair's whole number,
        // narrower than either glyph's advance alone — the shaping
        // SKFont.MeasureText never showed.
        var spec = Spec(size: 11, family: "Arial");
        double pair = _measurer.MeasureWidth(spec, "AV");
        double characters = _measurer.MeasureWidth(spec, "A") + _measurer.MeasureWidth(spec, "V");

        Assert.True(pair < characters,
            $"the pair measured {pair}, the characters {characters} — the face did not shape");
    }

    [Fact]
    public void A_ligature_enters_the_advance()
    {
        // "ffl" shapes to one ligature glyph whose advance is narrower than the
        // three characters' sum — the ligature is in the width, not just the ink.
        var spec = Spec(size: 11, family: "Arial");
        double ligature = _measurer.MeasureWidth(spec, "ffl");
        double characters =
            _measurer.MeasureWidth(spec, "f") +
            _measurer.MeasureWidth(spec, "f") +
            _measurer.MeasureWidth(spec, "l");

        Assert.True(ligature < characters,
            $"the ligature measured {ligature}, the characters {characters} — the face did not shape");
    }

    [Fact]
    public void A_bigger_size_measures_wider()
    {
        double small = _measurer.MeasureWidth(Spec(size: 10), "hello world");
        double big = _measurer.MeasureWidth(Spec(size: 20), "hello world");

        Assert.True(big > small);
    }

    [Fact]
    public void Measure_line_height_carries_the_line_gap()
    {
        var spec = Spec(size: 11, family: "Carlito");

        double lineHeight = _measurer.MeasureLineHeight(spec);
        double natural = _measurer.MeasureAscent(spec) + _measurer.MeasureDescent(spec);

        // Word's single spacing stands at the full line height: never tighter than
        // ascent plus descent, and taller wherever the face states a line gap —
        // whatever face the substitution chain lands on.
        Assert.True(lineHeight >= natural);
    }

    [Fact]
    public void Ascent_and_descent_are_positive_and_scale_with_size()
    {
        var small = new FontSpec(null, false, false, SizePt: 10, Tracking: 0);
        var big = new FontSpec(null, false, false, SizePt: 20, Tracking: 0);

        double ascentSmall = _measurer.MeasureAscent(small);
        double descentSmall = _measurer.MeasureDescent(small);
        double ascentBig = _measurer.MeasureAscent(big);

        Assert.True(ascentSmall > 0);
        Assert.True(descentSmall > 0);
        // Metrics scale linearly with the size: doubling the size doubles the ascent.
        Assert.Equal(ascentSmall * 2, ascentBig, precision: 3);
    }

    [Fact]
    public void The_natural_line_height_is_the_ascent_plus_the_descent()
    {
        // For the engine's default face the two sum to very nearly one em — the bound
        // is loose on purpose: a different default face on a different machine may
        // differ, and the rule under test is that the sum is a sane line height.
        var spec = Spec(size: 12);
        double height = _measurer.MeasureAscent(spec) + _measurer.MeasureDescent(spec);

        Assert.InRange(height, 12 * 0.5, 12 * 2.0);
    }
}