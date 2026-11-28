using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

public class RichTextSerializerTests
{
    private static byte[] Render(WordDocument doc)
    {
        var stream = new MemoryStream();
        new OpenXmlDocxSerializer().Serialize(doc, stream);
        return stream.ToArray();
    }

    private static byte[] ExportPdf(WordDocument doc)
    {
        var stream = new MemoryStream();
        new QuestPdfExporter().Export(doc, stream);
        return stream.ToArray();
    }

    private static void AssertPdfHeader(byte[] bytes)
    {
        Assert.True(bytes.Length >= 4, "PDF output should be non-empty");
        var header = new[] { (byte)'%', (byte)'P', (byte)'D', (byte)'F' };
        Assert.True(bytes.AsSpan(0, 4).SequenceEqual(header),
            "PDF output must start with the %PDF magic number.");
    }

    [Fact]
    public void RoundTrip_MultiRun_PreservesBoldAndColor()
    {
        var doc = WordDocument.Create()
            .AddParagraph(r => r.Text("Normal ").Bold().Text("bold").Color(WordColor.Red));

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var runs = d.MainDocumentPart!.Document!.Body!.Descendants<Run>().ToList();

        Assert.True(runs.Count >= 2);
        var boldRuns = runs.Where(r => r.RunProperties?.Bold is not null).ToList();

        Assert.NotNull(boldRuns.FirstOrDefault(r => r.RunProperties?.Color is not null));
    }

    [Fact]
    public void RoundTrip_ParagraphAlignment_EmitsJustification()
    {
        var doc = WordDocument.Create()
            .AddParagraph(p => { p.Text = "Centered"; p.Alignment = WordAlignment.Center; });
        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var para = d.MainDocumentPart!.Document!.Body!.Descendants<Paragraph>().First();
        Assert.Equal(JustificationValues.Center,
            (JustificationValues)para.ParagraphProperties!.Justification!.Val!);
    }

    [Fact]
    public void RoundTrip_ParagraphSpacing_EmitsBeforeAndAfter()
    {
        var doc = WordDocument.Create()
            .AddParagraph(p => { p.Text = "Spaced"; p.SpacingBefore = 12; p.SpacingAfter = 6; });
        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var spacing = d.MainDocumentPart!.Document!.Body!.Descendants<Paragraph>()
            .First().ParagraphProperties!.SpacingBetweenLines!;
        Assert.Equal("240", spacing.Before!.Value);   // 12pt * 20
        Assert.Equal("120", spacing.After!.Value);     // 6pt * 20
    }

    [Fact]
    public void RoundTrip_Metadata_SetsCoreParts()
    {
        var doc = WordDocument.Create()
            .AddParagraph("Test")
            .Properties(p =>
            {
                p.Author = "FluentDocx";
                p.Title = "Test Title";
                p.Subject = "Subject";
                p.Keywords = "test;docx";
            });
        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var core = d.PackageProperties;
        Assert.Equal("FluentDocx", core.Creator);
        Assert.Equal("Test Title", core.Title);
        Assert.Equal("Subject", core.Subject);
        Assert.Equal("test;docx", core.Keywords);
    }

    [Fact]
    public void RoundTrip_NamedStyle_ResolvesInDocx()
    {
        var doc = WordDocument.Create()
            .Style("Accent", s =>
            {
                s.Bold = true;
                s.Color = WordColor.Red;
            })
            .AddParagraph(p =>
            {
                p.Text = "Accented";
                p.StyleName = "Accent";
            });
        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var stylesPart = d.MainDocumentPart!.StyleDefinitionsPart;
        Assert.NotNull(stylesPart);
        var style = stylesPart!.Styles!.Elements<Style>()
            .FirstOrDefault(s => s.StyleId?.Value == "Accent");
        Assert.NotNull(style);
        var para = d.MainDocumentPart.Document!.Body!.Descendants<Paragraph>().First();
        Assert.Equal("Accent", para.ParagraphProperties!.ParagraphStyleId!.Val!.Value);
    }

    [Fact]
    public void Pdf_MultiRun_ProducesValidOutput()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddParagraph(r => r.Text("Normal ").Bold().Text("bold").Color(WordColor.Red)));
        AssertPdfHeader(bytes);
    }

    [Fact]
    public void BackCompat_v1_SingleRunParagraph_StillWorks()
    {
        var bytes = Render(WordDocument.Create()
            .AddParagraph(p => { p.Text = "v1"; p.Bold = true; p.FontSize = 14; }));
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var run = d.MainDocumentPart!.Document!.Body!.Descendants<Run>().First();
        Assert.NotNull(run.RunProperties!.Bold);
        Assert.Equal("28", run.RunProperties.FontSize!.Val!.Value); // 14pt * 2 half-points
    }
}
