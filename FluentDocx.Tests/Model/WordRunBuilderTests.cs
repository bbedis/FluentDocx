using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Model;

/// <summary>
/// Tests for WordRunBuilder behavior exercised through the public API.
/// These tests verify that multi-run paragraphs with formatting are correctly serialized.
/// </summary>
public class WordRunBuilderTests
{
    private static byte[] Render(WordDocument doc)
    {
        using var ms = new MemoryStream();
        new OpenXmlDocxSerializer().Serialize(doc, ms);
        return ms.ToArray();
    }

    [Fact]
    public void AddParagraph_RunBuilder_ProducesMultiRun()
    {
        var doc = WordDocument.Create()
            .AddParagraph(r => r.Text("A").Text("B"));

        // Should produce a paragraph with two runs via the serializer.
        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var runs = d.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .ToList();

        Assert.Equal(2, runs.Count);
        Assert.Equal("A", runs[0].InnerText);
        Assert.Equal("B", runs[1].InnerText);
    }

    [Fact]
    public void AddParagraph_RunBuilder_Text_Bold_Italic()
    {
        var doc = WordDocument.Create()
            .AddParagraph(r => r.Bold().Text("Bold ")
                                 .Italic().Text("Italic"));

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var runs = d.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .ToList();

        Assert.Equal(2, runs.Count);
        Assert.NotNull(runs[0].RunProperties?.Bold);   // first run is bold
        Assert.NotNull(runs[1].RunProperties?.Italic); // second run is italic
    }

    [Fact]
    public void AddParagraph_RunBuilder_Text_FontSize()
    {
        var doc = WordDocument.Create()
            .AddParagraph(r => r.FontSize(24).Text("Big"));

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var runs = d.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .ToList();

        Assert.NotEmpty(runs);
        var sz = runs[0].RunProperties?.FontSize;
        Assert.NotNull(sz);
        Assert.Equal("48", sz.Val); // 24pt * 2 = 48 half-points
    }

    [Fact]
    public void AddParagraph_RunBuilder_Text_FontName()
    {
        var doc = WordDocument.Create()
            .AddParagraph(r => r.FontName("Courier").Text("Mono"));

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var runs = d.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .ToList();

        Assert.NotEmpty(runs);
        var rFonts = runs[0].RunProperties?.RunFonts;
        Assert.NotNull(rFonts);
        Assert.Equal("Courier", rFonts.Ascii);
    }

    [Fact]
    public void AddParagraph_RunBuilder_Text_Color()
    {
        var doc = WordDocument.Create()
            .AddParagraph(r => r.Color(WordColor.Red).Text("Red"));

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var runs = d.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .ToList();

        Assert.NotEmpty(runs);
        Assert.NotNull(runs[0].RunProperties?.Color);
    }

    [Fact]
    public void AddParagraph_RunBuilder_Text_Hyperlink_StoresUrl()
    {
        var doc = WordDocument.Create()
            .AddParagraph(r => r.Hyperlink("https://example.com").Text("Link"));

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        // HyperlinkUrl is stored on the run but not rendered as a Hyperlink element.
        // This tests that at minimum, the text content survives serialization.
        var runs = d.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .ToList();

        Assert.NotEmpty(runs);
        Assert.Equal("Link", runs[0].InnerText);
    }

    [Fact]
    public void AddParagraph_RunBuilder_Text_EmptyText_ValidRun()
    {
        var doc = WordDocument.Create()
            .AddParagraph(r => r.Text("").Text("NonEmpty"));

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var runs = d.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .ToList();

        Assert.Equal(2, runs.Count);
    }

    [Fact]
    public void AddParagraph_RunBuilder_FragmentedToken_Replaces()
    {
        var doc = WordDocument.Create()
            .AddParagraph(r => r.Text("Hello {{N").Text("ame}}!"));
        doc.Replace("Name", "Alice");

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var combined = string.Join("", d.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .Select(r => r.InnerText));

        Assert.Contains("Hello Alice!", combined);
    }

    [Fact]
    public void AddParagraph_RunBuilder_MultipleFormatting_PreservesAll()
    {
        var doc = WordDocument.Create()
            .AddParagraph(r => r.Bold()
                                 .Italic()
                                 .FontSize(14)
                                 .FontName("Arial")
                                 .Color(WordColor.Red)
                                 .Text("All"));

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var runs = d.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .ToList();

        Assert.NotEmpty(runs);
        var props = runs[0].RunProperties;
        Assert.NotNull(props);
        Assert.NotNull(props.Bold);
        Assert.NotNull(props.Italic);
        Assert.NotNull(props.FontSize);
        Assert.NotNull(props.RunFonts);
        Assert.NotNull(props.Color);
    }

    [Fact]
    public void AddParagraph_RunBuilder_NonNullConfigure_ThrowsOnNull()
    {
        var doc = WordDocument.Create();
        Assert.Throws<ArgumentNullException>(() => doc.AddParagraph((Action<WordParagraph>)null!));
    }

    [Fact]
    public void AddParagraph_RunBuilder_Chain_ReturnsThis()
    {
        var doc = WordDocument.Create();
        var result = doc.AddParagraph(r => r.Text("Test"));
        Assert.Same(doc, result);
    }

    [Fact]
    public void AddParagraph_RunBuilder_WithMerge_ProducesMultipleFiles()
    {
        var outputDir = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString());
        try
        {
            WordDocument.Create()
                .AddParagraph(r => r.Text("Hello {{Name}}!"))
                .Merge(new[] { "Alice", "Bob" }, (name, doc) => doc.Replace("Name", name), outputDir, "docx");

            var files = Directory.GetFiles(outputDir, "*.docx");
            Assert.Equal(2, files.Length);
        }
        finally
        {
            if (Directory.Exists(outputDir)) Directory.Delete(outputDir, true);
        }
    }
}
