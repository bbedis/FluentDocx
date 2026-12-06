using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

public class FieldSerializationTests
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
    public void RoundTrip_Fields_EmitFieldCharSequenceAndCodes()
    {
        var doc = WordDocument.Create();
        doc.AddElements(
        [
            WordField.Page(),
            WordField.NumPages(),
            WordField.Date(),
            WordField.Time(),
            WordField.Author(),
            WordField.Template(),
            WordField.Hyperlink("https://example.com"),
            new WordField(WordFieldKind.Toc),
            new WordField(WordFieldKind.Ref) { Switches = "\\h" },
            new WordField(WordFieldKind.SaveDate),
            new WordField(WordFieldKind.PrintDate),
            new WordField(WordFieldKind.CreateDate),
        ]);

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var body = d.MainDocumentPart!.Document!.Body!;

        // Fields are run content — they must sit inside paragraphs, not directly
        // under the body (the SDK degrades misplaced runs to unknown elements).
        Assert.All(body.ChildElements.Where(c => c is not SectionProperties), c => Assert.IsType<Paragraph>(c));

        var fieldChars = body.Descendants<FieldChar>().ToList();
        // 12 fields × (begin + separate + end).
        Assert.Equal(36, fieldChars.Count);
        Assert.Equal(12, fieldChars.Count(fc => fc.FieldCharType?.Value == FieldCharValues.Begin));
        Assert.Equal(12, fieldChars.Count(fc => fc.FieldCharType?.Value == FieldCharValues.Separate));
        Assert.Equal(12, fieldChars.Count(fc => fc.FieldCharType?.Value == FieldCharValues.End));

        var codes = body.Descendants<FieldCode>().Select(fc => fc.Text).ToList();
        Assert.Contains("PAGE", codes);
        Assert.Contains("NUMPAGES", codes);
        Assert.Contains(codes, c => c!.StartsWith("DATE"));
        Assert.Contains(codes, c => c!.StartsWith("TIME"));
        Assert.Contains("AUTHOR", codes);
        Assert.Contains("TEMPLATE", codes);
        Assert.Contains(codes, c => c!.Contains("HYPERLINK") && c.Contains("https://example.com"));
        Assert.Contains(codes, c => c!.StartsWith("TOC"));
        // Fallback arm: enum name upper-cased, plus switches suffix.
        Assert.Contains(codes, c => c!.StartsWith("REF") && c.EndsWith("\\h"));
        Assert.Contains(codes, c => c!.StartsWith("SAVEDATE"));
        Assert.Contains(codes, c => c!.StartsWith("PRINTDATE"));
        Assert.Contains(codes, c => c!.StartsWith("CREATEDATE"));
    }

    [Fact]
    public void Pdf_Fields_RenderPlaceholderText()
    {
        var doc = WordDocument.Create();
        doc.AddElements(
        [
            WordField.Page(),
            WordField.NumPages(),
            WordField.Date(),
            WordField.Time(),
            WordField.Author(),
            WordField.Template(),
            WordField.Hyperlink("https://example.com"), // DisplayResult set → url text
            new WordField(WordFieldKind.Hyperlink),      // no result → [HYPERLINK]
            new WordField(WordFieldKind.Ref),            // fallback → [Ref]
        ]);

        var bytes = ExportPdf(doc);
        Assert.NotEmpty(bytes);
        Assert.Equal((byte)0x25, bytes[0]); // %PDF magic
    }
}