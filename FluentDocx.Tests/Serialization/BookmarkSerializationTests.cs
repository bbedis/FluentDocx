using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

public class BookmarkSerializationTests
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
    public void RoundTrip_Bookmark_EmitsBookmarkStartAndEnd()
    {
        var doc = WordDocument.Create();
        doc.AddElements([new WordBookmark("Chapter1", "bookmarked text")]);

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var body = d.MainDocumentPart!.Document!.Body!;

        var start = Assert.Single(body.Descendants<BookmarkStart>());
        var end = Assert.Single(body.Descendants<BookmarkEnd>());
        Assert.Equal("Chapter1", start.Name!.Value);
        Assert.Equal(start.Id!.Value, end.Id!.Value);
        Assert.Contains(body.Descendants<Text>(), t => t.Text == "bookmarked text");
    }

    [Fact]
    public void RoundTrip_MultipleBookmarks_GetUniqueIds()
    {
        var doc = WordDocument.Create();
        doc.AddElements(
        [
            new WordBookmark("First", "one"),
            new WordBookmark("Second", "two"),
        ]);

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var body = d.MainDocumentPart!.Document!.Body!;

        var ids = body.Descendants<BookmarkStart>().Select(s => s.Id!.Value).ToList();
        Assert.Equal(2, ids.Count);
        Assert.Equal(ids.Count, ids.Distinct().Count());
    }

    [Fact]
    public void RoundTrip_BookmarkWithParagraph_KeepsOrder()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("before");
        doc.AddElements([new WordBookmark("Mid", "inside")]);
        doc.AddParagraph("after");

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var body = d.MainDocumentPart!.Document!.Body!;

        var paragraphs = body.Elements<Paragraph>().ToList();
        Assert.Equal(3, paragraphs.Count);
        Assert.Single(paragraphs[1].Descendants<BookmarkStart>());
    }

    [Fact]
    public void Pdf_Bookmark_ProducesValidOutput()
    {
        var doc = WordDocument.Create();
        doc.AddElements([new WordBookmark("Anchor", "visible text")]);

        var bytes = ExportPdf(doc);
        Assert.NotEmpty(bytes);
        Assert.Equal((byte)0x25, bytes[0]); // %PDF magic
    }
}