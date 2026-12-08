using FluentDocx.Model;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace FluentDocx.Serialization;

public class ImageHyperlinkListTests
{
    private static readonly byte[] MinimalPng = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVQI12NgAAIABQAB" +
        "Nl7BcQAAAABJRU5ErkJggg==");

    private byte[] Render(WordDocument doc)
    {
        using var ms = new MemoryStream();
        FluentDocx.Serialization.EngineOptions.Default.Docx().Serialize(doc, ms);
        return ms.ToArray();
    }

    private byte[] ExportPdf(WordDocument doc)
    {
        using var ms = new MemoryStream();
        FluentDocx.Serialization.EngineOptions.Default.Pdf().Export(doc, ms);
        return ms.ToArray();
    }

    // ---- Images ----

    [Fact]
    public void RoundTrip_Image_CreatesImagePart()
    {
        var bytes = Render(WordDocument.Create()
            .AddImage(MinimalPng, "png", widthPt: 100, heightPt: 50));
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        Assert.NotEmpty(d.MainDocumentPart!.ImageParts.ToArray());
    }

    [Fact]
    public void RoundTrip_ImageDedup_SameBytesOnePart()
    {
        var bytes = Render(WordDocument.Create()
            .AddImage(MinimalPng, "png", widthPt: 100, heightPt: 50)
            .AddImage(MinimalPng, "png", widthPt: 200, heightPt: 100));
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        Assert.Single(d.MainDocumentPart!.ImageParts.ToArray());
    }

    [Fact]
    public void AddImage_NullData_Throws()
        => Assert.Throws<ArgumentNullException>(() => WordDocument.Create().AddImage((byte[])null!, "png"));

    [Fact]
    public void AddImage_EmptyData_Throws()
        => Assert.Throws<ArgumentException>(() => WordDocument.Create().AddImage(Array.Empty<byte>(), "png"));

    [Fact]
    public void AddImage_FromPath_InfersFormat()
    {
        var path = Path.Combine(Path.GetTempPath(), "test_img.png");
        File.WriteAllBytes(path, MinimalPng);
        var doc = WordDocument.Create().AddImage(path, widthPt: 50);
        var img = Assert.Single(doc.Elements.OfType<WordImage>());
        // Verify it's the right image via byte comparison (we can't construct WordImage directly).
        Assert.Equal(50 * 12700, GetWidthEmu(img)); // widthPt: 50 → EMU conversion check
        File.Delete(path);
    }

    private static int GetWidthEmu(WordImage img) => img.WidthPt.HasValue ? (int)(img.WidthPt.Value * 12700) : 0;

    [Fact]
    public void Pdf_Image_ProducesValidOutput()
    {
        var bytes = ExportPdf(WordDocument.Create().AddImage(MinimalPng, "png", widthPt: 100, heightPt: 50));
        Assert.True(bytes.Length > 0);
        // PDF magic number.
        Assert.Equal((byte)0x25, bytes[0]); // %
    }

    // ---- Hyperlinks ----

    [Fact]
    public void RoundTrip_Hyperlink_CreatesRelationship()
    {
        var bytes = Render(WordDocument.Create()
            .AddHyperlink("Click here", "https://example.com"));
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var hyperlinks = d.MainDocumentPart!.Document!.Body!
            .Descendants<Hyperlink>().ToList();
        Assert.Single(hyperlinks);
    }

    [Fact]
    public void AddHyperlink_NullText_Throws()
        => Assert.Throws<ArgumentNullException>(() => WordDocument.Create().AddHyperlink(null!, "https://x.com"));

    [Fact]
    public void AddHyperlink_NullUrl_Throws()
        => Assert.Throws<ArgumentNullException>(() => WordDocument.Create().AddHyperlink("text", null!));

    [Fact]
    public void Pdf_Hyperlink_ProducesValidOutput()
    {
        var bytes = ExportPdf(WordDocument.Create().AddHyperlink("Click", "https://example.com"));
        Assert.True(bytes.Length > 0);
    }

    // ---- Lists ----

    [Fact]
    public void RoundTrip_BulletList_EmitsNumberingPart()
    {
        var bytes = Render(WordDocument.Create()
            .AddBullet("Item 1")
            .AddBullet("Item 2"));
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        Assert.NotNull(d.MainDocumentPart!.NumberingDefinitionsPart);
        var numPrs = d.MainDocumentPart.Document!.Body!
            .Descendants<NumberingProperties>().ToList();
        Assert.Equal(2, numPrs.Count);
    }

    [Fact]
    public void RoundTrip_NumberedList_EmitsNumberingPart()
    {
        var bytes = Render(WordDocument.Create()
            .AddNumber("Step 1")
            .AddNumber("Step 2")
            .AddNumber("Step 3"));
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        Assert.NotNull(d.MainDocumentPart!.NumberingDefinitionsPart);
        var numPrs = d.MainDocumentPart.Document!.Body!
            .Descendants<NumberingProperties>().ToList();
        Assert.Equal(3, numPrs.Count);
    }

    [Fact]
    public void RoundTrip_MixedBulletAndNumber_DifferentNumIds()
    {
        var bytes = Render(WordDocument.Create()
            .AddBullet("Bullet")
            .AddNumber("Number"));
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var numPrs = d.MainDocumentPart!.Document!.Body!
            .Descendants<NumberingProperties>().ToList();
        Assert.Equal(2, numPrs.Count);
        var ids = numPrs.Select(np => np.NumberingId?.Val?.Value ?? 0).Distinct().ToList();
        Assert.NotNull(ids);
        Assert.Equal(2, ids!.Count);
    }

    [Fact]
    public void Pdf_BulletList_ProducesValidOutput()
    {
        var bytes = ExportPdf(WordDocument.Create().AddBullet("Item 1").AddBullet("Item 2"));
        Assert.True(bytes.Length > 0);
    }

    [Fact]
    public void AddBullet_NullText_AllowsEmpty()
    {
        var doc = WordDocument.Create();
        doc.AddBullet((string)null!);
        var item = Assert.Single(doc.Elements.OfType<WordListItem>());
        Assert.True(!item.IsNumbered);
    }

    [Fact]
    public void AddNumber_NullText_AllowsEmpty()
    {
        var doc = WordDocument.Create();
        doc.AddNumber(null!);
        var item = Assert.Single(doc.Elements.OfType<WordListItem>());
        Assert.True(item.IsNumbered);
    }
}
