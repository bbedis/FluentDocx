using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// A list Word writes <em>through a style</em> states its numbering, its spacing and its
/// indent in that style rather than on the paragraph. The reference therefore has to
/// travel with the item: a round trip that dropped it left all three unapplied and the
/// document reflowed in Word even though its numbering part came back verbatim.
/// </summary>
public sealed class ListItemStyleTests
{
    private const string WNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    /// <summary>
    /// Builds a source package shaped like a real CV's list — a bullet paragraph stating
    /// its numbering through numId 7, optionally naming a style beside it.
    /// </summary>
    /// <param name="styleId">The <c>w:pStyle</c> to state, or null for none.</param>
    /// <param name="mark">The paragraph mark's own run properties, or null for none.</param>
    private static byte[] BuildSource(string? styleId, ParagraphMarkRunProperties? mark = null)
    {
        using var package = new MemoryStream();
        using (var word = WordprocessingDocument.Create(package, WordprocessingDocumentType.Document))
        {
            var main = word.AddMainDocumentPart();

            var properties = new ParagraphProperties(
                new NumberingProperties(
                    new NumberingLevelReference { Val = 0 },
                    new NumberingId { Val = 7 }));

            // CT_PPr admits exactly one pStyle and puts it first.
            if (styleId is not null)
                properties.InsertAt(new ParagraphStyleId { Val = styleId }, 0);

            if (mark is not null)
                properties.AppendChild(mark);

            main.Document = new Document(
                new Body(new Paragraph(properties, new Run(new Text("a bullet.")))));
            main.Document.Save();

            main.AddNewPart<NumberingDefinitionsPart>().FeedData(new MemoryStream(Encoding.UTF8.GetBytes(
                $"""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <w:numbering xmlns:w="{WNamespace}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="&#61623;"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="7"><w:abstractNumId w:val="0"/></w:num></w:numbering>
                """)));
        }

        return package.ToArray();
    }

    private static WordDocument Load(byte[] source)
    {
        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, new MemoryStream(source));
        return target;
    }

    private static byte[] RoundTrip(WordDocument doc)
    {
        using var output = new MemoryStream();
        new OpenXmlDocxSerializer().Serialize(doc, output);
        return output.ToArray();
    }

    private static string BodyXml(byte[] package)
    {
        using var zip = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        using var stream = zip.GetEntry("word/document.xml")!
            .Open();
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    [Fact]
    public void A_list_item_keeps_the_style_the_source_paragraph_stated()
    {
        using var doc = Load(BuildSource("ListBullet"));

        var item = Assert.Single(doc.Elements.OfType<WordListItem>());
        Assert.Equal("ListBullet", item.StyleName);
    }

    [Fact]
    public void A_round_trip_writes_the_style_reference_back()
    {
        using var doc = Load(BuildSource("ListBullet"));

        var xml = BodyXml(RoundTrip(doc));

        Assert.Contains("<w:pStyle", xml);
        Assert.Contains("ListBullet", xml);
    }

    [Fact]
    public void A_pure_round_trip_of_a_list_that_stated_no_style_writes_none()
    {
        using var doc = Load(BuildSource(null));

        var item = Assert.Single(doc.Elements.OfType<WordListItem>());
        Assert.Null(item.StyleName);

        // The synthesised ListParagraph is what made Word repaginate a document whose
        // own paragraphs stated no style — it must not reappear here.
        Assert.DoesNotContain("<w:pStyle", BodyXml(RoundTrip(doc)));
    }

    /// <summary>
    /// A list item's paragraph mark is read and written the same way a paragraph's is:
    /// the block is a full run-property block, so the weight and the colour of the pilcrow
    /// travel with it rather than only its face and its size.
    /// </summary>
    [Fact]
    public void A_list_item_keeps_its_marks_weight_and_colour()
    {
        using var doc = Load(BuildSource(null, new ParagraphMarkRunProperties(
            new RunFonts { Ascii = "Arial" },
            new Bold(),
            new Color { Val = "333399" })));

        var item = Assert.Single(doc.Elements.OfType<WordListItem>());

        Assert.Equal("Arial", item.MarkFontName);
        Assert.True(item.MarkBold);
        Assert.Equal("333399", item.MarkColor?.Hex);
        Assert.Null(item.MarkItalic);

        // Looked up by local name: the document's elements are all in the w: namespace,
        // and an Element("rPr") with no namespace matches none of them.
        var body = XDocument.Parse(BodyXml(RoundTrip(doc))).Root!
            .Elements().Single(e => e.Name.LocalName == "body");
        var pPr = body.Elements().Single(e => e.Name.LocalName == "p")
            .Elements().Single(e => e.Name.LocalName == "pPr");
        var mark = pPr.Elements().Single(e => e.Name.LocalName == "rPr");

        Assert.Equal(
            ["rFonts", "b", "color"],
            mark.Elements().Select(e => e.Name.LocalName));
    }

    [Fact]
    public void An_item_the_user_adds_states_no_style_and_takes_the_synthesised_one()
    {
        using var doc = WordDocument.Create();
        doc.AddBullet("a bullet.");

        var item = Assert.Single(doc.Elements.OfType<WordListItem>());
        Assert.Null(item.StyleName);

        Assert.Contains("ListParagraph", BodyXml(RoundTrip(doc)));
    }
}