using FluentDocx.Model;
using FluentDocx.Rendering;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Rendering;

/// <summary>
/// §G.4: the family this package ships, and the two things that follow from shipping it.
/// The face answers before the machine's families do, so a document naming it renders the
/// same wherever it runs; a family the package does not carry is still substituted, and
/// the substitution is now a thing a caller can ask about.
/// </summary>
public sealed class BundledFontsTests
{
    private const string Shipped = "Inter";
    private const string NotShipped = "NonexistentFont12345";

    [Fact]
    public void The_package_ships_the_family_it_names()
    {
        Assert.Contains(Shipped, BundledFonts.Families);
    }

    [Fact]
    public void Match_answers_every_emphasis_the_package_ships()
    {
        using var normal = BundledFonts.Match(Shipped, bold: false, italic: false);
        using var bold = BundledFonts.Match(Shipped, bold: true, italic: false);
        using var italic = BundledFonts.Match(Shipped, bold: false, italic: true);
        using var boldItalic = BundledFonts.Match(Shipped, bold: true, italic: true);

        Assert.NotNull(normal);
        Assert.NotNull(bold);
        Assert.NotNull(italic);
        Assert.NotNull(boldItalic);

        Assert.All(new[] { normal, bold, italic, boldItalic }, face => Assert.Equal(Shipped, face!.FamilyName));
        Assert.False(normal!.IsBold);
        Assert.False(normal.IsItalic);
        Assert.True(bold!.IsBold);
        Assert.False(bold.IsItalic);
        Assert.False(italic!.IsBold);
        Assert.True(italic.IsItalic);
        Assert.True(boldItalic!.IsBold);
        Assert.True(boldItalic.IsItalic);
    }

    [Fact]
    public void Match_answers_null_for_a_family_the_package_does_not_ship()
    {
        Assert.Null(BundledFonts.Match(NotShipped, bold: false, italic: false));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    public void Match_rejects_a_family_that_is_not_stated(string? familyName)
    {
        // Null is an ArgumentNullException, empty an ArgumentException — both are an
        // ArgumentException to the caller, so the test does not narrow further.
        Assert.ThrowsAny<ArgumentException>(
            () => BundledFonts.Match(familyName!, bold: false, italic: false));
    }

    [Fact]
    public void Two_callers_are_handed_different_faces_of_the_same_shipped_family()
    {
        using var first = BundledFonts.Match(Shipped, bold: false, italic: false);
        using var second = BundledFonts.Match(Shipped, bold: false, italic: false);

        Assert.NotNull(first);
        Assert.NotNull(second);
        Assert.NotSame(first, second);
    }

    [Fact]
    public void A_shipped_family_resolves_without_being_substituted()
    {
        using var resolver = new SkiaFontResolver();

        var typeface = resolver.Resolve(Shipped, bold: false, italic: false);

        Assert.Equal(Shipped, typeface.FamilyName);
        Assert.Empty(resolver.Substitutions);
    }

    [Fact]
    public void A_family_the_package_does_not_ship_is_still_substituted()
    {
        using var resolver = new SkiaFontResolver();

        var typeface = resolver.Resolve(NotShipped, bold: false, italic: false);

        Assert.NotNull(typeface);
        Assert.Contains(NotShipped, resolver.Substitutions);
    }

    [Fact]
    public void A_shipped_face_outlives_the_resolver_that_handed_it_out()
    {
        // The resolver disposes every face it hands out; the bytes behind them do not,
        // so the next export builds its own from the same font rather than drawing on a
        // disposed face.
        var first = new SkiaFontResolver();
        first.Resolve(Shipped, bold: false, italic: false);
        first.Dispose();

        using var second = new SkiaFontResolver();
        var typeface = second.Resolve(Shipped, bold: true, italic: false);

        Assert.Equal(Shipped, typeface.FamilyName);
        Assert.True(typeface.IsBold);
    }

    [Fact]
    public void The_exporter_records_what_it_had_to_substitute()
    {
        var exporter = new SkiaPdfExporter();
        using var doc = WordDocument.Create(EngineOptions.Default with { Pdf = () => exporter });
        doc.AddParagraph(r => r.FontName(NotShipped).Text("Swapped."));

        using var stream = new MemoryStream();
        exporter.Export(doc, stream);

        Assert.Contains(NotShipped, exporter.Substitutions);
    }

    [Fact]
    public void The_exporter_records_nothing_when_every_family_was_there()
    {
        var exporter = new SkiaPdfExporter();
        using var doc = WordDocument.Create(EngineOptions.Default with { Pdf = () => exporter });
        doc.AddParagraph(r => r.FontName(Shipped).Text("Shipped."));

        using var stream = new MemoryStream();
        exporter.Export(doc, stream);

        Assert.Empty(exporter.Substitutions);
    }
}