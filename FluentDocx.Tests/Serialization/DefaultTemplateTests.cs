using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// The default template every document now carries: Word's default styles
/// (always), the Office theme the styles reference, the font table, page
/// margins in every section, and numbering that names its bullet glyph.
/// </summary>
public class DefaultTemplateTests
{
    private static byte[] RenderDocx(WordDocument doc)
    {
        using var ms = new MemoryStream();
        new OpenXmlDocxSerializer().Serialize(doc, ms);
        return ms.ToArray();
    }

    private static string ReadPartXml(OpenXmlPart part)
    {
        using var stream = part.GetStream();
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    // ---- styles: always present, Word's defaults first ----

    [Fact]
    public void StylesPart_AlwaysPresent_EvenWithoutRegisteredStyles()
    {
        var bytes = RenderDocx(WordDocument.Create().AddParagraph("plain"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var styles = d.MainDocumentPart!.StyleDefinitionsPart!.Styles!;

        Assert.NotNull(styles.GetFirstChild<DocDefaults>());
        Assert.Contains(styles.Elements<Style>(), s => s.StyleId?.Value == "Normal");
        // Heading 1–9, Title and the rest of Word's default set.
        for (var level = 1; level <= 9; level++)
            Assert.Contains(styles.Elements<Style>(), s => s.StyleId?.Value == $"Heading{level}");
        Assert.Contains(styles.Elements<Style>(), s => s.StyleId?.Value == "Title");
        Assert.Contains(styles.Elements<Style>(), s => s.StyleId?.Value == "ListParagraph");
    }

    [Fact]
    public void StylesPart_DocDefaults_CarryWordSpacingAndFontSize()
    {
        var bytes = RenderDocx(WordDocument.Create().AddParagraph("plain"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var defaults = d.MainDocumentPart!.StyleDefinitionsPart!.Styles!
            .GetFirstChild<DocDefaults>()!;

        var pPrDefault = defaults.GetFirstChild<ParagraphPropertiesDefault>()!;
        // w:pPrDefault's w:pPr is a CT_PPrBase — the SDK types it
        // ParagraphPropertiesBaseStyle, not the body's ParagraphProperties.
        var spacing = pPrDefault.GetFirstChild<ParagraphPropertiesBaseStyle>()!
            .GetFirstChild<SpacingBetweenLines>()!;
        Assert.Equal("200", spacing.After?.Value);
        Assert.Equal("276", spacing.Line?.Value);

        var rPrDefault = defaults.GetFirstChild<RunPropertiesDefault>()!;
        // Same base-style typing as the paragraph side.
        var size = rPrDefault.GetFirstChild<RunPropertiesBaseStyle>()!
            .GetFirstChild<FontSize>()!;
        Assert.Equal("22", size.Val);
    }

    [Fact]
    public void StylesXmlWith_NullUserStyles_Throws()
    {
        Assert.Throws<ArgumentNullException>(
            () => DefaultTemplate.StylesXmlWith(null!));
    }

    [Fact]
    public void StylesPart_UserStylesMergedAfterDefaults()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .Style("MySection", s => { s.Bold = true; })
            .AddParagraph("plain"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var styles = d.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
        var ids = styles.Elements<Style>().Select(s => s.StyleId?.Value).ToList();

        Assert.Contains("Normal", ids);
        Assert.Contains("MySection", ids);
        // The registered style comes after the defaults, and no id is duplicated.
        Assert.True(ids.IndexOf("MySection") > ids.IndexOf("Normal"));
        Assert.Equal(ids.Count, ids.Distinct().Count());
    }

    [Fact]
    public void StylesPart_UserStyleReusingDefaultId_DropsTheDefault()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .Style("Heading1", s => { s.FontSize = 40; })
            .AddParagraph(p => { p.StyleName = "Heading1"; p.Text = "big"; }));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var styles = d.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
        var heading1 = styles.Elements<Style>()
            .Where(s => s.StyleId?.Value == "Heading1")
            .ToList();

        // Exactly one — the registered one, which wins.
        Assert.Single(heading1);
        Assert.NotNull(heading1[0].StyleRunProperties?.FontSize);
        Assert.Equal("80", heading1[0].StyleRunProperties!.FontSize!.Val); // 40pt * 2
    }

    // ---- theme ----

    [Fact]
    public void ThemePart_CarriesOfficeFontsAndColours()
    {
        var bytes = RenderDocx(WordDocument.Create().AddParagraph("plain"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var theme = d.MainDocumentPart!.ThemePart!;
        var xml = ReadPartXml(theme);

        Assert.Contains("<a:latin typeface=\"Calibri\"/>", xml);   // major font
        Assert.Contains("<a:latin typeface=\"Cambria\"/>", xml);   // minor font
        Assert.Contains("<a:srgbClr val=\"4F81BD\"/>", xml);       // accent1
        Assert.Contains("<a:srgbClr val=\"1F497D\"/>", xml);       // dk2 / text2
    }

    // ---- font table ----

    [Fact]
    public void FontTablePart_DeclaresTheCommonFamilies()
    {
        var bytes = RenderDocx(WordDocument.Create().AddParagraph("plain"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var xml = ReadPartXml(d.MainDocumentPart!.FontTablePart!);

        foreach (var font in new[] { "Calibri", "Cambria", "Times New Roman", "Arial", "Symbol", "Wingdings" })
            Assert.Contains($"<w:font w:name=\"{font}\">", xml);
        // More than the handful Word's own template ships with.
        Assert.True(xml.Split("<w:font ").Length - 1 >= 15, "font table should declare at least 15 fonts");
    }

    // ---- page geometry ----

    [Fact]
    public void SectionProperties_EmitWordDefaultMargins()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddParagraph("one")
            .AddSection()
            .AddParagraph("two"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var sectPrs = d.MainDocumentPart!.Document!.Body!
            .Descendants<SectionProperties>().ToList();

        foreach (var sectPr in sectPrs)
        {
            // Assert on the written XML — the SDK's pgMar property types are
            // asymmetric, and what matters is the attribute values on the wire.
            var xml = sectPr.OuterXml;
            Assert.Contains("w:top=\"1440\"", xml);
            Assert.Contains("w:right=\"1800\"", xml);
            Assert.Contains("w:bottom=\"1440\"", xml);
            Assert.Contains("w:left=\"1800\"", xml);
            Assert.Contains("w:header=\"720\"", xml);
            Assert.Contains("w:footer=\"720\"", xml);
            Assert.Contains("<w:cols", xml);
            Assert.Contains("<w:docGrid", xml);
        }
    }

    // ---- numbering ----

    [Fact]
    public void BulletNumbering_DefinesGlyphAndHangingIndent()
    {
        var bytes = RenderDocx(WordDocument.Create().AddBullet("item"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var xml = ReadPartXml(d.MainDocumentPart!.NumberingDefinitionsPart!);

        Assert.Contains("<w:lvlText w:val=\"&#61623;\"", xml);          // the Symbol bullet glyph
        Assert.Contains("<w:rFonts w:ascii=\"Symbol\" w:hAnsi=\"Symbol\"", xml);
        Assert.Contains("<w:lvlJc w:val=\"left\"/>", xml);
        Assert.Contains("<w:tabs><w:tab w:val=\"num\" w:pos=\"360\"/></w:tabs>", xml);
        Assert.Contains("<w:ind w:left=\"360\" w:hanging=\"360\"/>", xml);
        // CT_Numbering order: every abstractNum before every num. The trailing
        // space keeps the search off <w:abstractNumId>.
        Assert.True(xml.IndexOf("<w:abstractNum ", StringComparison.Ordinal)
                < xml.IndexOf("<w:num ", StringComparison.Ordinal));
    }

    [Fact]
    public void NumberedNumbering_SecondAbstractNumAlsoBeforeNums()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddBullet("b")
            .AddNumber("n"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var xml = ReadPartXml(d.MainDocumentPart!.NumberingDefinitionsPart!);

        var lastAbstract = xml.LastIndexOf("<w:abstractNum ", StringComparison.Ordinal);
        var firstNum = xml.IndexOf("<w:num ", StringComparison.Ordinal);
        Assert.True(lastAbstract < firstNum, "both abstractNums must precede both nums");
        Assert.Contains("<w:lvlText w:val=\"%1.\" />", xml);
    }

    [Fact]
    public void BulletIndent_SetterOverridesTheFixedGeometry_WithExplicitValues()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddBullet(b =>
            {
                b.Text = "x";
                b.LeftIndent = 24;
                b.HangingIndent = 12;
            }));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var ind = d.MainDocumentPart!.Document!.Body!
            .Descendants<Indentation>().Single();

        // 24 pt → 480 twips left, 12 pt → 240 hanging — the caller's numbers, not
        // the template's fixed 18/18.
        Assert.Equal("480", ind.Left?.Value);
        Assert.Equal("240", ind.Hanging?.Value);
    }

    [Fact]
    public void BulletParagraph_CarriesListParagraphStyle_SoConsecutiveBulletsStayTight()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddBullet("one")
            .AddBullet("two"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var docXml = ReadPartXml(d.MainDocumentPart!);

        // The style is what collapses the gap between bullets — style-scoped, so
        // the collapse stops at a section header instead of running sections together.
        // The SDK keeps the xmlns on the element, so count the style id, not the tag.
        Assert.Equal(2, docXml.Split("ListParagraph").Length - 1);
    }
}