using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

public class ParagraphFormattingTests
{
    private static byte[] Render(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(doc, ms);
        return ms.ToArray();
    }

    private static byte[] ExportPdf(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Pdf().Export(doc, ms);
        return ms.ToArray();
    }

    [Fact]
    public void RoundTrip_TextPathParagraphFontSize_EmitsFontSize()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.FontSize = 14; });

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var sizes = d.MainDocumentPart!.Document!.Body!.Descendants<FontSize>().Select(f => (string?)f.Val).ToList();
        Assert.Contains("28", sizes); // 14pt → 28 half-points
    }

    [Fact]
    public void RoundTrip_TextPathParagraphColor_EmitsColor()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Color = WordColor.Blue; });

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var colors = d.MainDocumentPart!.Document!.Body!
            .Descendants<DocumentFormat.OpenXml.Wordprocessing.Color>()
            .Select(c => (string?)c.Val).ToList();
        Assert.Contains(WordColor.Blue.Hex, colors);
    }

    [Fact]
    public void RoundTrip_BuilderPathParagraphColor_EmitsColor()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Text("colored"));
        doc.Elements.OfType<WordParagraph>().Single().Color = WordColor.Red;

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var colors = d.MainDocumentPart!.Document!.Body!
            .Descendants<DocumentFormat.OpenXml.Wordprocessing.Color>()
            .Select(c => (string?)c.Val).ToList();
        Assert.Contains(WordColor.Red.Hex, colors);
    }

    [Fact]
    public void Pdf_MultiRunParagraph_CenterAndRightAlignment()
    {
        var center = WordDocument.Create().AddParagraph(r => r.Text("a").Bold().Text("b"));
        center.Elements.OfType<WordParagraph>().Single().Alignment = WordAlignment.Center;

        var right = WordDocument.Create().AddParagraph(r => r.Text("c").Italic().Text("d"));
        right.Elements.OfType<WordParagraph>().Single().Alignment = WordAlignment.Right;

        foreach (var doc in new[] { center, right })
        {
            var bytes = ExportPdf(doc);
            Assert.NotEmpty(bytes);
            Assert.Equal((byte)0x25, bytes[0]);
        }
    }

    [Fact]
    public void Pdf_HeadingParagraphWithRunColor_Renders()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Text("Heading").Color(WordColor.Red));
        doc.Elements.OfType<WordParagraph>().Single().HeadingLevel = 1;

        var bytes = ExportPdf(doc);
        Assert.NotEmpty(bytes);
        Assert.Equal((byte)0x25, bytes[0]);
    }
}