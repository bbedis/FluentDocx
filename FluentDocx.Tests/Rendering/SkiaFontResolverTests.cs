using FluentDocx.Rendering;
using SkiaSharp;

namespace FluentDocx.Tests.Rendering;

/// <summary>
/// The resolver's chain: strict match first, substitution recorded and quiet, cache
/// per spec. Arial is assumed present — it ships on macOS and Windows, the platforms
/// SkiaSharp 4.159.0 carries native assets for; the substitution tests use a family
/// no machine has, so they hold anywhere.
/// </summary>
public sealed class SkiaFontResolverTests
{
    [Fact]
    public void ANull_family_resolves_to_the_engine_default()
    {
        using var resolver = new SkiaFontResolver();

        var typeface = resolver.Resolve(null, bold: false, italic: false);

        Assert.Equal(SKTypeface.Default.FamilyName, typeface.FamilyName);
    }

    [Fact]
    public void AKnown_family_resolves_to_its_own_face()
    {
        using var resolver = new SkiaFontResolver();

        var typeface = resolver.Resolve("Arial", bold: false, italic: false);

        Assert.Equal("Arial", typeface.FamilyName);
        Assert.Empty(resolver.Substitutions);
    }

    [Fact]
    public void ABold_request_returns_a_bold_face()
    {
        using var resolver = new SkiaFontResolver();

        var typeface = resolver.Resolve("Arial", bold: true, italic: false);

        Assert.True(typeface.IsBold);
    }

    [Fact]
    public void AnItalic_request_returns_an_italic_face()
    {
        using var resolver = new SkiaFontResolver();

        var typeface = resolver.Resolve("Arial", bold: false, italic: true);

        Assert.True(typeface.IsItalic);
    }

    [Fact]
    public void AnUnknown_family_is_substituted_and_the_substitution_recorded()
    {
        using var resolver = new SkiaFontResolver();

        var typeface = resolver.Resolve("NonexistentFont12345", bold: false, italic: false);

        Assert.NotNull(typeface);
        Assert.Contains("NonexistentFont12345", resolver.Substitutions);
    }

    [Fact]
    public void The_same_spec_resolves_to_the_same_cached_instance()
    {
        using var resolver = new SkiaFontResolver();

        var first = resolver.Resolve("Arial", bold: true, italic: false);
        var second = resolver.Resolve(new FontSpec("Arial", Bold: true, Italic: false, SizePt: 99, Tracking: 0));

        Assert.Same(first, second);
    }

    [Fact]
    public void ADifferent_emphasis_is_a_different_cache_entry()
    {
        using var resolver = new SkiaFontResolver();

        var normal = resolver.Resolve("Arial", bold: false, italic: false);
        var bold = resolver.Resolve("Arial", bold: true, italic: false);

        Assert.NotSame(normal, bold);
    }

    [Fact]
    public void ADisposed_resolver_refuses_to_resolve()
    {
        var resolver = new SkiaFontResolver();
        resolver.Dispose();

        Assert.Throws<ObjectDisposedException>(() => resolver.Resolve("Arial", false, false));
    }

    [Fact]
    public void Disposing_twice_is_quiet()
    {
        var resolver = new SkiaFontResolver();
        resolver.Resolve("Arial", false, false);
        resolver.Dispose();
        resolver.Dispose();
    }
}