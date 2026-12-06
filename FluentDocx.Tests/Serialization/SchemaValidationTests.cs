using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Validates the OOXML this library emits against the ECMA-376 schema.
/// </summary>
/// <remarks>
/// Round-trip and XML-inspection tests cannot catch a malformed document: both the
/// SDK and Word tolerate output the schema rejects, so a wrong element name simply
/// reads back as absent and the tests still pass. The validator is the only check
/// that notices. It caught <c>w:pageSize</c>, which is not an OOXML element at all
/// — the page size and orientation were silently dropped from every document.
/// </remarks>
public class SchemaValidationTests
{
    /// <summary>Serializes <paramref name="doc"/> and returns the schema errors, if any.</summary>
    private static string Validate(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(doc, ms);

        using var word = WordprocessingDocument.Open(new MemoryStream(ms.ToArray()), false);
        return string.Join(
            Environment.NewLine,
            new OpenXmlValidator().Validate(word.MainDocumentPart!).Select(e => e.Description));
    }

    [Fact]
    public void SimpleDocument_IsSchemaValid()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("hello");

        Assert.Empty(Validate(doc));
    }

    [Fact]
    public void LandscapeDocument_IsSchemaValid()
    {
        var doc = WordDocument.Create();
        doc.Landscape().AddParagraph("wide");

        Assert.Empty(Validate(doc));
    }

    [Fact]
    public void DocumentWithHeaderFooterAndSection_IsSchemaValid()
    {
        var doc = WordDocument.Create();
        doc.Header(h => h.Text("top")).Footer(f => f.Text("bottom"));
        doc.AddParagraph("first page");
        doc.AddSection().AddParagraph("second page");

        Assert.Empty(Validate(doc));
    }

    [Fact]
    public void DocumentWithTable_IsSchemaValid()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow(r => r.AddCell("a").AddCell("b")));

        Assert.Empty(Validate(doc));
    }

    [Fact]
    public void DocumentWithFootnoteAndComment_IsSchemaValid()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("text").AddFootnote("a note").AddComment("a comment");

        Assert.Empty(Validate(doc));
    }
}