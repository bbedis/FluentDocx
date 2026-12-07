using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// D4.5 — the loader hyperlink defect. The docstring always promised the loader
/// parses hyperlinks; it did not. A document carrying a hyperlink now survives
/// Load → Save with the link and its text intact.
/// </summary>
public class HyperlinkLoaderTests
{
    private static byte[] Render(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(doc, ms);
        return ms.ToArray();
    }

    [Fact]
    public void RoundTrip_Hyperlink_ReadsBackWithTextAndUrl()
    {
        var doc = WordDocument.Create();
        doc.AddHyperlink("FluentDocx", "https://example.com/fluentdocx");

        using var source = new MemoryStream(Render(doc));
        var loaded = WordDocument.Load(source);

        var link = Assert.Single(loaded.Elements.OfType<WordHyperlink>());
        Assert.Equal("FluentDocx", link.Text);
        Assert.Equal("https://example.com/fluentdocx", link.Url);
    }

    [Fact]
    public void RoundTrip_HyperlinkAmongParagraphs_KeepsDocumentOrder()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("before");
        doc.AddHyperlink("the link", "https://example.com");
        doc.AddParagraph("after");

        using var source = new MemoryStream(Render(doc));
        var loaded = WordDocument.Load(source);

        // The hyperlink is a body-level element, so it keeps its place among
        // the paragraphs rather than collapsing into one.
        Assert.Equal(3, loaded.Elements.Count);
        Assert.IsType<WordParagraph>(loaded.Elements[0]);
        Assert.IsType<WordHyperlink>(loaded.Elements[1]);
        Assert.IsType<WordParagraph>(loaded.Elements[2]);
        Assert.Equal("before", ((WordParagraph)loaded.Elements[0]).Text);
        Assert.Equal("the link", ((WordHyperlink)loaded.Elements[1]).Text);
        Assert.Equal("after", ((WordParagraph)loaded.Elements[2]).Text);
    }

    [Fact]
    public void RoundTrip_MultipleHyperlinks_AllReadBack()
    {
        var doc = WordDocument.Create();
        doc.AddHyperlink("first", "https://example.com/1");
        doc.AddHyperlink("second", "https://example.com/2");

        using var source = new MemoryStream(Render(doc));
        var loaded = WordDocument.Load(source);

        var links = loaded.Elements.OfType<WordHyperlink>().ToList();
        Assert.Equal(2, links.Count);
        Assert.Equal("first", links[0].Text);
        Assert.Equal("https://example.com/1", links[0].Url);
        Assert.Equal("second", links[1].Text);
        Assert.Equal("https://example.com/2", links[1].Url);
    }

    [Fact]
    public void RoundTrip_LoadThenSave_KeepsTheLinkIntact()
    {
        // The plan's verification: the link survives a second save, not just
        // the first load.
        var doc = WordDocument.Create();
        doc.AddHyperlink("again", "https://example.com/again");

        using var first = new MemoryStream(Render(doc));
        var loaded = WordDocument.Load(first);

        using var second = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(loaded, second);
        second.Seek(0, System.IO.SeekOrigin.Begin);

        using var third = new MemoryStream();
        second.CopyTo(third);
        third.Seek(0, System.IO.SeekOrigin.Begin);
        var reloaded = WordDocument.Load(third);

        var link = Assert.Single(reloaded.Elements.OfType<WordHyperlink>());
        Assert.Equal("again", link.Text);
        Assert.Equal("https://example.com/again", link.Url);
    }

    [Fact]
    public void UnresolvableRelationship_RecoversTheTextWithoutTheLink()
    {
        // Hand-craft a package whose w:hyperlink names a relationship the part
        // does not carry: the link cannot be rebuilt, but the text must not be
        // lost. The serializer always creates a resolvable relationship, so this
        // is the only way to reach the fallback.
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            var link = new Hyperlink { Id = "rIdMissing" };
            link.AppendChild(new Run(new Text("orphan text")));
            var paragraph = new Paragraph();
            paragraph.AppendChild(link);
            main.Document = new Document(new Body(paragraph));
            main.Document.Save();
        }

        ms.Seek(0, System.IO.SeekOrigin.Begin);
        var loaded = WordDocument.Load(ms);

        // The link is gone (unresolvable) but the text survived as a paragraph.
        Assert.Empty(loaded.Elements.OfType<WordHyperlink>());
        var recovered = Assert.Single(loaded.Elements.OfType<WordParagraph>());
        Assert.Equal("orphan text", recovered.Text);
    }
}