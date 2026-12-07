using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// D4.1 — run decorations and underline styles. Each property is asserted against
/// the emitted OOXML, the full <c>CT_RPr</c> sequence order is asserted (not mere
/// presence), and each round-trips through <c>Load</c>.
/// </summary>
public class RunFormattingTailTests
{
    private static byte[] Render(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(doc, ms);
        return ms.ToArray();
    }

    private static RunProperties FirstRunProperties(WordDocument doc)
    {
        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        return d.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .First()
            .RunProperties!;
    }

    #region The fourteen decorations

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Builder_EachDecoration_EmitsItsElement(bool viaBuilder)
    {
        // Every decoration is asserted in both the builder and the flat path.
        var doc = WordDocument.Create();
        if (viaBuilder)
        {
            doc.AddParagraph(r => r
                .AllCaps().SmallCaps().DoubleStrike().Emboss().Imprint()
                .Hidden().WebHidden().NoProof().Outline().Shadow()
                .RightToLeft().ComplexScript().SpecVanish().SnapToGrid()
                .Text("x"));
        }
        else
        {
            doc.AddParagraph(p =>
            {
                p.Text = "x";
                p.AllCaps = true; p.SmallCaps = true; p.DoubleStrike = true;
                p.Emboss = true; p.Imprint = true; p.Hidden = true;
                p.WebHidden = true; p.NoProof = true; p.Outline = true;
                p.Shadow = true; p.RightToLeft = true; p.ComplexScript = true;
                p.SpecVanish = true; p.SnapToGrid = true;
            });
        }

        var rPr = FirstRunProperties(doc);
        Assert.NotNull(rPr.GetFirstChild<Caps>());
        Assert.NotNull(rPr.GetFirstChild<SmallCaps>());
        Assert.NotNull(rPr.GetFirstChild<DoubleStrike>());
        Assert.NotNull(rPr.GetFirstChild<Emboss>());
        Assert.NotNull(rPr.GetFirstChild<Imprint>());
        Assert.NotNull(rPr.GetFirstChild<Vanish>());
        Assert.NotNull(rPr.GetFirstChild<WebHidden>());
        Assert.NotNull(rPr.GetFirstChild<NoProof>());
        Assert.NotNull(rPr.GetFirstChild<Outline>());
        Assert.NotNull(rPr.GetFirstChild<Shadow>());
        Assert.NotNull(rPr.GetFirstChild<RightToLeftText>());
        Assert.NotNull(rPr.GetFirstChild<ComplexScript>());
        Assert.NotNull(rPr.GetFirstChild<SpecVanish>());
        Assert.NotNull(rPr.GetFirstChild<SnapToGrid>());
    }

    [Fact]
    public void UnstatedDecorations_EmitNothing()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("plain");

        var rPr = FirstRunProperties(doc);
        Assert.Null(rPr?.GetFirstChild<Caps>());
        Assert.Null(rPr?.GetFirstChild<Shadow>());
    }

    #endregion

    #region Underline styles

    [Fact]
    public void UnderlineBool_StillEmitsSingle()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Underline().Text("x"));

        Assert.Equal("single", FirstRunProperties(doc).Underline!.Val?.ToString());
    }

    [Fact]
    public void UnderlineStyle_EmitsItsNamedValue()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.UnderlineStyle(WordUnderline.Wave).Text("x"));

        Assert.Equal("wave", FirstRunProperties(doc).Underline!.Val?.ToString());
    }

    [Fact]
    public void UnderlineStyle_WinsOverTheBool()
    {
        // A stated style is the more specific answer.
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Underline().UnderlineStyle(WordUnderline.Double).Text("x"));

        Assert.Equal("double", FirstRunProperties(doc).Underline!.Val?.ToString());
    }

    [Fact]
    public void UnderlineStyle_None_ClearsTheLine()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.UnderlineStyle(WordUnderline.None).Text("x"));

        Assert.Equal("none", FirstRunProperties(doc).Underline!.Val?.ToString());
    }

    [Theory]
    [InlineData(WordUnderline.None, "none")]
    [InlineData(WordUnderline.Single, "single")]
    [InlineData(WordUnderline.Words, "words")]
    [InlineData(WordUnderline.Double, "double")]
    [InlineData(WordUnderline.Dotted, "dotted")]
    [InlineData(WordUnderline.DottedHeavy, "dottedHeavy")]
    [InlineData(WordUnderline.DashedHeavy, "dashedHeavy")]
    [InlineData(WordUnderline.DashLong, "dashLong")]
    [InlineData(WordUnderline.DashLongHeavy, "dashLongHeavy")]
    [InlineData(WordUnderline.Wave, "wave")]
    [InlineData(WordUnderline.WavyHeavy, "wavyHeavy")]
    [InlineData(WordUnderline.WavyDouble, "wavyDouble")]
    [InlineData(WordUnderline.Thick, "thick")]
    [InlineData(WordUnderline.Dash, "dash")]
    [InlineData(WordUnderline.DotDash, "dotDash")]
    [InlineData(WordUnderline.DotDotDash, "dotDotDash")]
    [InlineData(WordUnderline.DashDotHeavy, "dashDotHeavy")]
    [InlineData(WordUnderline.DashDotDotHeavy, "dashDotDotHeavy")]
    public void UnderlineStyle_EveryValue_EmitsItsOoxmlName(WordUnderline style, string expected)
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.UnderlineStyle(style).Text("x"));

        Assert.Equal(expected, FirstRunProperties(doc).Underline!.Val?.ToString());

        // Both directions of the map: the value must read back through Load.
        // Single is the bool case — it and Underline=true both emit w:u
        // val="single", so the loader canonicalises it back to the bool.
        using var source = new MemoryStream(Render(doc));
        var paragraph = WordDocument.Load(source).Elements.OfType<WordParagraph>().Single();
        if (style == WordUnderline.Single)
        {
            Assert.True(paragraph.Underline);
            Assert.Null(paragraph.UnderlineStyle);
        }
        else
        {
            Assert.Equal(style, paragraph.UnderlineStyle);
        }
    }

    #endregion

    #region CT_RPr sequence order

    [Fact]
    public void RunProperties_AreEmittedInFullCT_RPrOrder()
    {
        // The whole decoration set plus the D3.1 properties, in one run — the
        // order is the defect class presence-only tests cannot see.
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r
            .FontName("Calibri")
            .Bold().Italic()
            .AllCaps().SmallCaps()
            .Strike().DoubleStrike()
            .Outline().Shadow().Emboss().Imprint().NoProof().SnapToGrid()
            .Hidden().WebHidden()
            .Color(WordColor.Red)
            .CharacterSpacing(1)
            .FontSize(12)
            .Highlight(WordHighlight.Green)
            .UnderlineStyle(WordUnderline.Wave)
            .Superscript()
            .RightToLeft().ComplexScript().SpecVanish()
            .Text("all"));

        var rPr = FirstRunProperties(doc);
        var order = rPr.ChildElements.Select(e => e.LocalName).ToList();

        Assert.Equal(
            ["rFonts", "b", "i", "caps", "smallCaps", "strike", "dstrike",
             "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid",
             "vanish", "webHidden", "color", "spacing", "sz", "highlight", "u",
             "vertAlign", "rtl", "cs", "specVanish"],
            order);
    }

    [Fact]
    public void FullyDecoratedRun_IsSchemaValid()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r
            .AllCaps().SmallCaps().DoubleStrike().Emboss().Imprint()
            .Hidden().WebHidden().NoProof().Outline().Shadow()
            .RightToLeft().ComplexScript().SpecVanish().SnapToGrid()
            .UnderlineStyle(WordUnderline.Wave)
            .Text("x"));

        using var ms = new MemoryStream(Render(doc));
        using var word = WordprocessingDocument.Open(ms, false);
        var errors = new OpenXmlValidator().Validate(word.MainDocumentPart!).Select(e => e.Description).ToList();

        Assert.Empty(errors);
    }

    #endregion

    #region Round-trip

    [Fact]
    public void RoundTrip_DecorationsAndUnderlineStyle_ReadBackThroughLoad()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r
            .AllCaps().Shadow().Hidden().RightToLeft()
            .UnderlineStyle(WordUnderline.Wave)
            .Text("x"));

        using var source = new MemoryStream(Render(doc));
        var loaded = WordDocument.Load(source);
        var paragraph = loaded.Elements.OfType<WordParagraph>().Single();

        Assert.Equal(true, paragraph.AllCaps);
        Assert.Equal(true, paragraph.Shadow);
        Assert.Equal(true, paragraph.Hidden);
        Assert.Equal(true, paragraph.RightToLeft);
        Assert.Equal(WordUnderline.Wave, paragraph.UnderlineStyle);
    }

    [Fact]
    public void RoundTrip_UnderlineStyleNone_ReadBackAsNone()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.UnderlineStyle(WordUnderline.None).Text("x"));

        using var source = new MemoryStream(Render(doc));
        var loaded = WordDocument.Load(source);

        Assert.Equal(WordUnderline.None,
            loaded.Elements.OfType<WordParagraph>().Single().UnderlineStyle);
    }

    [Fact]
    public void RoundTrip_UnderlineBool_ReadBackAsUnderline()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Underline().Text("x"));

        using var source = new MemoryStream(Render(doc));
        var loaded = WordDocument.Load(source);

        Assert.True(loaded.Elements.OfType<WordParagraph>().Single().Underline);
    }

    #endregion

    #region Baseline and clone

    [Fact]
    public void ParagraphDecoration_ReachesTheRunWhenTheRunDidNotSay()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Text("baseline"));
        doc.Elements.OfType<WordParagraph>().Single().Shadow = true;

        Assert.NotNull(FirstRunProperties(doc).GetFirstChild<Shadow>());
    }

    [Fact]
    public void Clone_CarriesDecorationsAndUnderlineStyle()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.AllCaps().UnderlineStyle(WordUnderline.Wave).Text("cloned"));

        var clones = doc.CloneElements(doc.Elements);
        var clonedDoc = WordDocument.Create();
        clonedDoc.AddElements(clones);

        var rPr = FirstRunProperties(clonedDoc);
        Assert.NotNull(rPr.GetFirstChild<Caps>());
        Assert.Equal("wave", rPr.Underline!.Val?.ToString());
    }

    #endregion
}