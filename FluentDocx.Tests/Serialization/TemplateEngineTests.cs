using FluentDocx.Model;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace FluentDocx.Serialization;

public class TemplateEngineTests
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), $"fluentdocx_test_{Guid.NewGuid()}");

    public TemplateEngineTests()
    {
        Directory.CreateDirectory(_tempDir);
    }

    private byte[] Render(WordDocument doc)
    {
        using var ms = new MemoryStream();
        FluentDocx.Serialization.EngineOptions.Default.Docx().Serialize(doc, ms);
        return ms.ToArray();
    }

    // ---- Replace (single-run token) ----

    [Fact]
    public void Replace_SingleRun_ReplacesToken()
    {
        var doc = WordDocument.Create()
            .AddParagraph("Hello {{Name}}, welcome!");
        doc.Replace("Name", "Alice");
        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var text = string.Join("", d.MainDocumentPart!.Document!.Body!
            .Descendants<Run>().Select(r => r.InnerText));
        Assert.Contains("Hello Alice, welcome!", text);
    }

    [Fact]
    public void Replace_MultipleTokens_AllReplaced()
    {
        var doc = WordDocument.Create()
            .AddParagraph("{{First}} {{Last}} — age: {{Age}}");
        doc.Replace("First", "John").Replace("Last", "Doe").Replace("Age", "30");
        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var text = string.Join("", d.MainDocumentPart!.Document!.Body!
            .Descendants<Run>().Select(r => r.InnerText));
        Assert.Contains("John Doe — age: 30", text);
    }

    [Fact]
    public void Replace_TokenNotFound_NoChange()
    {
        var doc = WordDocument.Create().AddParagraph("Hello World");
        doc.Replace("Missing", "Value");
        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var text = string.Join("", d.MainDocumentPart!.Document!.Body!
            .Descendants<Run>().Select(r => r.InnerText));
        Assert.Equal("Hello World", text);
    }

    [Fact]
    public void Replace_FragmentedToken_SplitsAcrossRuns()
    {
        // Build a paragraph with fragmented token: "Hello {{N", "ame}}!"
        var doc = WordDocument.Create().AddParagraph(r =>
            r.Text("Hello {{N").Text("ame}}!"));
        doc.Replace("Name", "Alice");
        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var text = string.Join("", d.MainDocumentPart!.Document!.Body!
            .Descendants<Run>().Select(r => r.InnerText));
        Assert.Contains("Hello Alice!", text);
        Assert.DoesNotContain("{{", text);
    }

    [Fact]
    public void Replace_NullToken_Throws()
    {
        var doc = WordDocument.Create().AddParagraph("Hello");
        Assert.Throws<ArgumentNullException>(() => doc.Replace(null!, "value"));
    }

    [Fact]
    public void Replace_NullValue_SetsEmpty()
    {
        var doc = WordDocument.Create().AddParagraph("Hello {{Name}}!");
        doc.Replace("Name", null!);
        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var text = string.Join("", d.MainDocumentPart!.Document!.Body!
            .Descendants<Run>().Select(r => r.InnerText));
        Assert.DoesNotContain("{{", text);
    }

    // ---- Merge (batch rendering) ----

    [Fact]
    public void Merge_ProducesNDocuments()
    {
        var outputDir = Path.Combine(_tempDir, "merge_out");
        Directory.CreateDirectory(outputDir);

        WordDocument.Create()
            .AddParagraph("Invoice for {{Customer}}")
            .Merge(
                new[] { "Alice", "Bob", "Charlie" },
                (customer, doc) => doc.Replace("Customer", customer),
                outputDir,
                "docx");

        var files = Directory.GetFiles(outputDir, "*.docx");
        Assert.Equal(3, files.Length);
        foreach (var file in files)
        {
            using var d = WordprocessingDocument.Open(file, false);
            Assert.NotNull(d.MainDocumentPart!.Document!.Body);
        }
    }

    [Fact]
    public void Merge_Pdf_ProducesNPdfs()
    {
        var outputDir = Path.Combine(_tempDir, "merge_pdf_out");
        Directory.CreateDirectory(outputDir);

        WordDocument.Create()
            .AddParagraph("Report for {{Name}}")
            .Merge(
                new[] { "Alice", "Bob" },
                (name, doc) => doc.Replace("Name", name),
                outputDir,
                "pdf");

        var files = Directory.GetFiles(outputDir, "*.pdf");
        Assert.Equal(2, files.Length);
    }

    [Fact]
    public void Merge_NullRecords_Throws()
    {
        var doc = WordDocument.Create().AddParagraph("Hello {{Name}}");
        Assert.Throws<ArgumentNullException>(() =>
            doc.Merge<object>(null!, (_, __) => { }, _tempDir, "docx"));
    }

    // Cleanup
    ~TemplateEngineTests()
    {
        if (Directory.Exists(_tempDir))
            Directory.Delete(_tempDir, true);
    }
}
