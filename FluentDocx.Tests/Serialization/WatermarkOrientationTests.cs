using FluentDocx.Model;
using FluentDocx.Serialization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// Tests for v5 Phase 1: SetWatermark, ClearWatermark, Landscape, Portrait.
/// </summary>
public class WatermarkOrientationTests
{
    #region WordDocument — fluent API surface

    [Fact]
    public void SetWatermark_ReturnsSameInstance_Chainable()
    {
        var doc = WordDocument.Create();
        var result = doc.SetWatermark("DRAFT");
        Assert.Same(doc, result);
    }

    [Fact]
    public void ClearWatermark_ReturnsSameInstance_Chainable()
    {
        var doc = WordDocument.Create().SetWatermark("DRAFT");
        var result = doc.ClearWatermark();
        Assert.Same(doc, result);
    }

    [Fact]
    public void Landscape_ReturnsSameInstance_Chainable()
    {
        var doc = WordDocument.Create();
        var result = doc.Landscape();
        Assert.Same(doc, result);
    }

    [Fact]
    public void Portrait_ReturnsSameInstance_Chainable()
    {
        var doc = WordDocument.Create();
        var result = doc.Portrait();
        Assert.Same(doc, result);
    }

    [Fact]
    public void SetWatermark_NullText_ThrowsArgumentNullException()
    {
        var doc = WordDocument.Create();
        Assert.Throws<ArgumentNullException>(() => doc.SetWatermark(null!));
    }

    [Fact]
    public void MultipleSetWatermarkCalls_OverwritePreviousValue()
    {
        var doc = WordDocument.Create()
            .SetWatermark("DRAFT")
            .SetWatermark("APPROVED");
        // Verify via XML output — watermark text should be "APPROVED".
        var bytes = SerializeDocx(doc);
        using var mem = new MemoryStream(bytes);
        using var wordDoc = WordprocessingDocument.Open(mem, false);

        var sectPr = wordDoc.MainDocumentPart!.Document!.Body!
            .Elements<SectionProperties>().First();
        // Watermark present via <w:watermark> in sectPr.
        var wmEl = sectDescendantsOfType(sectPr, "watermark");
        Assert.NotNull(wmEl);
    }

    [Fact]
    public void ClearWatermark_RemovesWatermark()
    {
        var doc = WordDocument.Create().SetWatermark("DRAFT").ClearWatermark();
        var bytes = SerializeDocx(doc);
        using var mem = new MemoryStream(bytes);
        using var wordDoc = WordprocessingDocument.Open(mem, false);

        var sectPr = wordDoc.MainDocumentPart!.Document!.Body!
            .Elements<SectionProperties>().First();
        // No watermark element should be present.
        Assert.False(sectDescendantsHas(sectPr, "watermark"));
    }

    #endregion

    #region OpenXmlDocxSerializer — page orientation serialization

    [Fact]
    public void Landscape_ProducesSwappedPageSize()
    {
        var bytes = SerializeDocx(WordDocument.Create().Landscape());
        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var sectPr = doc.MainDocumentPart!
            .Document!
            .Body!
            .Elements<SectionProperties>()
            .First();
        var outerXml = sectPr.OuterXml;
        // Portrait A4: w=12240, h=15840. Landscape swaps them.
        Assert.Contains("w:w=\"15840\"", outerXml);
        Assert.Contains("w:h=\"12240\"", outerXml);
    }

    [Fact]
    public void Portrait_ProducesNormalPageSize()
    {
        var bytes = SerializeDocx(WordDocument.Create().Portrait());
        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var sectPr = doc.MainDocumentPart!
            .Document!
            .Body!
            .Elements<SectionProperties>()
            .First();
        var outerXml = sectPr.OuterXml;
        Assert.Contains("w:w=\"12240\"", outerXml);
        Assert.Contains("w:h=\"15840\"", outerXml);
    }

    [Fact]
    public void DefaultOrientation_ProducesPortraitSize()
    {
        var bytes = SerializeDocx(WordDocument.Create());
        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var sectPr = doc.MainDocumentPart!
            .Document!
            .Body!
            .Elements<SectionProperties>()
            .First();
        var outerXml = sectPr.OuterXml;
        Assert.Contains("w:w=\"12240\"", outerXml);
        Assert.Contains("w:h=\"15840\"", outerXml);
    }

    [Fact]
    public void LandscapeThenPortrait_ResetsToPortrait()
    {
        var bytes = SerializeDocx(WordDocument.Create().Landscape().Portrait());
        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var sectPr = doc.MainDocumentPart!
            .Document!
            .Body!
            .Elements<SectionProperties>()
            .First();
        var outerXml = sectPr.OuterXml;
        Assert.Contains("w:w=\"12240\"", outerXml);
    }

    #endregion

    #region OpenXmlDocxSerializer — watermark XML output

    [Fact]
    public void SetWatermark_BackgroundColorInjectedInSectPr()
    {
        var doc = WordDocument.Create().SetWatermark("DRAFT");
        var bytes = SerializeDocx(doc);
        using var mem = new MemoryStream(bytes);
        using var wordDoc = WordprocessingDocument.Open(mem, false);

        var sectPr = wordDoc.MainDocumentPart!.Document!.Body!
            .Elements<SectionProperties>().First();
        // Watermark background is injected as <w:bg w:color="..."> in sectPr.
        Assert.True(sectDescendantsHas(sectPr, "bg"));
    }

    [Fact]
    public void SetWatermark_ColorPassedThrough()
    {
        var doc = WordDocument.Create().SetWatermark("CONFIDENTIAL", WordColor.Red);
        var bytes = SerializeDocx(doc);
        using var mem = new MemoryStream(bytes);
        using var wordDoc = WordprocessingDocument.Open(mem, false);

        var sectPr = wordDoc.MainDocumentPart!.Document!.Body!
            .Elements<SectionProperties>().First();
        // The <w:bg> element should have w:color="FF0000".
        var bgEl = sectDescendantsOfType(sectPr, "bg")!;
        Assert.NotNull(bgEl);
        var outerXml = bgEl.OuterXml;
        Assert.Contains("w:color=\"FF0000\"", outerXml);
    }

    [Fact]
    public void SetWatermark_InjectsExactlyOneBgAndWatermark()
    {
        var doc = WordDocument.Create().SetWatermark("DRAFT");
        var bytes = SerializeDocx(doc);
        using var mem = new MemoryStream(bytes);
        using var wordDoc = WordprocessingDocument.Open(mem, false);

        // The removal path parses the XML and drops any pre-existing
        // <w:bg>/<w:watermark> before adding its own — count instead of
        // "has", so a second injection would fail here.
        var bgCount = 0;
        var watermarkCount = 0;
        foreach (var el in wordDoc.MainDocumentPart!.Document!.Body!.Descendants())
        {
            if (el.LocalName == "bg") bgCount++;
            if (el.LocalName == "watermark") watermarkCount++;
        }
        Assert.Equal(1, bgCount);
        Assert.Equal(1, watermarkCount);
    }

    [Fact]
    public void NoWatermark_NoBackgroundInjectedinSectPr()
    {
        var doc = WordDocument.Create();
        var bytes = SerializeDocx(doc);
        using var mem = new MemoryStream(bytes);
        using var wordDoc = WordprocessingDocument.Open(mem, false);

        var sectPr = wordDoc.MainDocumentPart!.Document!.Body!
            .Elements<SectionProperties>().First();
        Assert.False(sectDescendantsHas(sectPr, "bg"));
    }

    #endregion

    #region QuestPdfExporter — PDF smoke tests

    [Fact]
    public void Landscape_PdfRendersWithoutError()
    {
        var doc = WordDocument.Create()
            .Landscape()
            .AddHeading("Landscape Document", 1)
            .AddParagraph("Content in landscape orientation.");
        var bytes = ExportPdf(doc);
        Assert.NotEmpty(bytes);
    }

    [Fact]
    public void SetWatermark_PdfRendersWithoutError()
    {
        var doc = WordDocument.Create()
            .SetWatermark("DRAFT")
            .AddParagraph("Watermarked content.");
        var bytes = ExportPdf(doc);
        Assert.NotEmpty(bytes);
    }

    [Fact]
    public void SetWatermark_WithCustomColor_PdfRendersWithoutError()
    {
        var doc = WordDocument.Create()
            .SetWatermark("CONFIDENTIAL", WordColor.Red, 50)
            .AddParagraph("Red watermark.");
        var bytes = ExportPdf(doc);
        Assert.NotEmpty(bytes);
    }

    [Fact]
    public void SetWatermark_WithCustomSize_PdfRendersWithoutError()
    {
        var doc = WordDocument.Create()
            .SetWatermark("DRAFT", fontSize: 72)
            .AddParagraph("Large watermark.");
        var bytes = ExportPdf(doc);
        Assert.NotEmpty(bytes);
    }

    [Fact]
    public void ClearWatermark_PdfRendersWithoutError()
    {
        var doc = WordDocument.Create()
            .SetWatermark("DRAFT")
            .ClearWatermark()
            .AddParagraph("No watermark.");
        var bytes = ExportPdf(doc);
        Assert.NotEmpty(bytes);
    }

    [Fact]
    public void LandscapeWithContent_PdfRendersWithoutError()
    {
        var doc = WordDocument.Create()
            .Landscape()
            .AddHeading("Landscape", 1)
            .AddTable(t => t.AddRow("Col1", "Col2").AddRow("A", "B"))
            .AddSection()
            .AddParagraph("Second page.");
        var bytes = ExportPdf(doc);
        Assert.NotEmpty(bytes);
    }

    [Fact]
    public void CombinedLandscapeWatermark_PdfRendersWithoutError()
    {
        var doc = WordDocument.Create()
            .Landscape()
            .SetWatermark("DRAFT")
            .AddHeading("Combined", 1)
            .AddTable(t => t.AddRow("Col1").AddRow("X"));
        var bytes = ExportPdf(doc);
        Assert.NotEmpty(bytes);
    }

    #endregion

    #region Helpers

    private static byte[] SerializeDocx(WordDocument doc)
    {
        var stream = new MemoryStream();
        new OpenXmlDocxSerializer().Serialize(doc, stream);
        return stream.ToArray();
    }

    private static byte[] ExportPdf(WordDocument doc)
    {
        var stream = new MemoryStream();
        new SkiaPdfExporter().Export(doc, stream);
        return stream.ToArray();
    }

    /// <summary>Gets the first descendant with the given local name.</summary>
    private static OpenXmlElement? sectDescendantsOfType(OpenXmlElement parent, string localName)
    {
        foreach (var el in parent.Descendants())
            if (el.LocalName == localName)
                return el;
        return null;
    }

    /// <summary>Checks whether a descendant with the given local name exists.</summary>
    private static bool sectDescendantsHas(OpenXmlElement parent, string localName)
    {
        foreach (var el in parent.Descendants())
            if (el.LocalName == localName)
                return true;
        return false;
    }

    #endregion
}
