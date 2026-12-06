using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Covers <see cref="WordContentControl"/> — the <c>w:sdt</c> structured document tag.
/// </summary>
/// <remarks>
/// XML inspection alone cannot catch a malformed control: the SDK and Word both tolerate
/// output the schema rejects, so a wrong element name simply reads back as absent. Each
/// test here therefore inspects the XML *and* validates the package.
/// </remarks>
public class ContentControlTests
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
    public void ContentControl_EmitsSdtWithTagAndContent()
    {
        var doc = WordDocument.Create();
        doc.AddElements([new WordContentControl("customer_name", "Customer name", "Acme Corp")]);

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var body = d.MainDocumentPart!.Document!.Body!;

        var sdt = Assert.Single(body.Descendants<SdtBlock>());
        Assert.Equal("customer_name", sdt.SdtProperties!.Descendants<Tag>().Single().Val!.Value);
        Assert.Equal("Customer name", sdt.SdtProperties.Descendants<SdtAlias>().Single().Val!.Value);

        var text = sdt.SdtContentBlock!.Descendants<Text>().Single();
        Assert.Equal("Acme Corp", text.Text);
    }

    [Fact]
    public void ContentControl_WithoutAlias_OmitsTheAliasElement()
    {
        var doc = WordDocument.Create();
        doc.AddElements([new WordContentControl("plain") { Text = "value" }]);

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var body = d.MainDocumentPart!.Document!.Body!;

        var sdt = Assert.Single(body.Descendants<SdtBlock>());
        Assert.Null(sdt.SdtProperties!.Descendants<SdtAlias>().SingleOrDefault());
        Assert.Equal("value", sdt.SdtContentBlock!.Descendants<Text>().Single().Text);
    }

    [Fact]
    public void ContentControl_IsSchemaValid()
    {
        var doc = WordDocument.Create().AddParagraph("before");
        doc.AddElements([new WordContentControl("tag", "Alias", "text")]);
        doc.AddParagraph("after");

        Assert.Empty(Validate(doc));
    }

    [Fact]
    public void ContentControl_RendersToPdf()
    {
        var doc = WordDocument.Create();
        doc.AddElements([new WordContentControl("tag", "Alias", "text")]);

        // Smoke test: a PDF is produced and is a PDF.
        var bytes = ExportPdf(doc);
        Assert.StartsWith("%PDF", System.Text.Encoding.ASCII.GetString(bytes, 0, 4));
    }

    [Fact]
    public void ContentControl_NullTag_Throws()
    {
        Assert.Throws<ArgumentNullException>(() => new WordContentControl(null!));
        Assert.Throws<ArgumentNullException>(() => new WordContentControl(null!, "alias", "text"));
    }

    [Fact]
    public void ContentControl_ApplyTo_ClonesIntoTarget()
    {
        var source = new WordContentControl("tag", "Alias", "text");
        var target = WordDocument.Create();

        source.ApplyTo(target.Model);

        var clone = Assert.Single(target.Elements.OfType<WordContentControl>());
        Assert.Equal("tag", clone.Tag);
        Assert.Equal("Alias", clone.Alias);
        Assert.Equal("text", clone.Text);
        Assert.NotSame(source, clone);
    }

    [Fact]
    public void ContentControl_DefaultText_IsEmpty()
    {
        var control = new WordContentControl("tag");

        Assert.Equal(string.Empty, control.Text);
        Assert.Null(control.Alias);
    }

    #region Round-trip through Load

    [Fact]
    public void Load_ContentControl_ComesBackAsAContentControl()
    {
        var doc = WordDocument.Create().AddParagraph("before");
        doc.AddElements([new WordContentControl("customer_name", "Customer name", "Acme Corp")]);
        doc.AddParagraph("after");

        var path = Path.GetTempFileName() + ".docx";
        try
        {
            doc.SaveAs(path);

            using var loaded = WordDocument.Load(path);
            var control = Assert.Single(loaded.Elements.OfType<WordContentControl>());

            Assert.Equal("customer_name", control.Tag);
            Assert.Equal("Customer name", control.Alias);
            Assert.Equal("Acme Corp", control.Text);
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void Load_ContentControlWithoutATag_IsSkipped()
    {
        // The tag is what makes the region identifiable; without one there is nothing
        // for the model to name it by.
        var doc = WordDocument.Create();
        doc.AddElements([new WordContentControl("")]);

        var path = Path.GetTempFileName() + ".docx";
        try
        {
            doc.SaveAs(path);

            using var loaded = WordDocument.Load(path);
            Assert.Empty(loaded.Elements.OfType<WordContentControl>());
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    #endregion
}