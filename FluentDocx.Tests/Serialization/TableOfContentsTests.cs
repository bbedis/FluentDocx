using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Covers <see cref="WordTableOfContents"/>. The library emits the <c>TOC</c> field and
/// lets Word build the entries; these tests pin the instruction and the schema.
/// </summary>
public class TableOfContentsTests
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

    private static string Validate(WordDocument doc)
    {
        using var word = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        return string.Join(
            Environment.NewLine,
            new OpenXmlValidator().Validate(word.MainDocumentPart!).Select(e => e.Description));
    }

    [Fact]
    public void TableOfContents_EmitsTocFieldWithDefaultLevels()
    {
        var doc = WordDocument.Create();
        doc.AddElements([new WordTableOfContents()]);

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var body = d.MainDocumentPart!.Document!.Body!;

        var code = Assert.Single(body.Descendants<FieldCode>());
        Assert.Equal("TOC \\o \"1-3\" \\h \\z \\u", code.Text);

        // The canonical field-character sequence Word expects.
        var chars = body.Descendants<FieldChar>().Select(c => c.FieldCharType!.Value).ToList();
        Assert.Equal(
            [FieldCharValues.Begin, FieldCharValues.Separate, FieldCharValues.End],
            chars);
    }

    [Fact]
    public void TableOfContents_MaxLevel_SetsTheInstructionRange()
    {
        var doc = WordDocument.Create();
        doc.AddElements([new WordTableOfContents { MaxLevel = 5 }]);

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var body = d.MainDocumentPart!.Document!.Body!;

        Assert.Equal("TOC \\o \"1-5\" \\h \\z \\u", body.Descendants<FieldCode>().Single().Text);
    }

    [Fact]
    public void TableOfContents_Placeholder_IsEmittedAsTheFieldResult()
    {
        var doc = WordDocument.Create();
        doc.AddElements([new WordTableOfContents { Placeholder = "building…" }]);

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var body = d.MainDocumentPart!.Document!.Body!;

        Assert.Contains(body.Descendants<Text>(), t => t.Text == "building…");
    }

    [Fact]
    public void TableOfContents_IsSchemaValid()
    {
        var doc = WordDocument.Create().AddHeading("Title", 1);
        doc.AddElements([new WordTableOfContents()]);
        doc.AddParagraph("body");

        Assert.Empty(Validate(doc));
    }

    [Fact]
    public void TableOfContents_RendersToPdf()
    {
        var doc = WordDocument.Create();
        doc.AddElements([new WordTableOfContents()]);

        var bytes = ExportPdf(doc);
        Assert.StartsWith("%PDF", System.Text.Encoding.ASCII.GetString(bytes, 0, 4));
    }

    [Fact]
    public void TableOfContents_MaxLevel_OutOfRange_Throws()
    {
        var toc = new WordTableOfContents();

        Assert.Throws<ArgumentOutOfRangeException>(() => toc.MaxLevel = 0);
        Assert.Throws<ArgumentOutOfRangeException>(() => toc.MaxLevel = 10);
    }

    [Fact]
    public void TableOfContents_ApplyTo_ClonesIntoTarget()
    {
        var source = new WordTableOfContents { MaxLevel = 4 };
        var target = WordDocument.Create();

        source.ApplyTo(target.Model);

        var clone = Assert.Single(target.Elements.OfType<WordTableOfContents>());
        Assert.Equal(4, clone.MaxLevel);
        Assert.NotSame(source, clone);
    }
}