using Bogus;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// D4.4 — core properties. Every field round-trips through Save →
/// ExtractProperties, including the two the loader used to get wrong:
/// Keywords (read from the field the serializer never wrote) and the newly
/// separated Comments.
/// </summary>
public class CorePropertiesTests
{
    private static byte[] Render(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(doc, ms);
        return ms.ToArray();
    }

    [Fact]
    public void RoundTrip_EveryCoreProperty_ReadsBack()
    {
        var doc = WordDocument.Create();
        var author = new Faker().Name.FullName();
        doc.Properties(p =>
        {
            p.Author = author;
            p.Title = "A Report";
            p.Subject = "Testing";
            p.Keywords = "alpha, beta";
            p.Category = "Reports";
            p.Comments = "An abstract of the document";
            p.LastModifiedBy = "Editor";
            p.Revision = "7";
            p.Version = "1.2";
            p.Created = new DateTime(2026, 12, 7, 10, 0, 0, DateTimeKind.Utc);
            p.Modified = new DateTime(2026, 12, 7, 11, 0, 0, DateTimeKind.Utc);
        });

        using var source = new MemoryStream(Render(doc));
        var props = EngineOptions.Default.DocxLoader().ExtractProperties(source);

        Assert.Equal(author, props.Author);
        Assert.Equal("A Report", props.Title);
        Assert.Equal("Testing", props.Subject);
        Assert.Equal("alpha, beta", props.Keywords);
        Assert.Equal("Reports", props.Category);
        Assert.Equal("An abstract of the document", props.Comments);
        Assert.Equal("Editor", props.LastModifiedBy);
        Assert.Equal("7", props.Revision);
        Assert.Equal("1.2", props.Version);

        // The five new fields above are strings and round-trip exactly. The two
        // dates round-trip as the same *instant* but not the same Kind — the OPC
        // package returns them in local time, a pre-existing behaviour D4.4 did
        // not introduce and does not paper over.
        Assert.Equal(
            new DateTime(2026, 12, 7, 10, 0, 0, DateTimeKind.Utc),
            props.Created?.ToUniversalTime());
        Assert.Equal(
            new DateTime(2026, 12, 7, 11, 0, 0, DateTimeKind.Utc),
            props.Modified?.ToUniversalTime());
    }

    [Fact]
    public void RoundTrip_Keywords_IsNotConfusedWithComments()
    {
        // The defect D4.4 fixed: keywords used to read from the Description
        // field the serializer never wrote, and Comments now owns that field.
        // Setting both must keep them distinct across a round-trip.
        var doc = WordDocument.Create();
        doc.Properties(p => { p.Keywords = "kw"; p.Comments = "abstract"; });

        using var source = new MemoryStream(Render(doc));
        var props = EngineOptions.Default.DocxLoader().ExtractProperties(source);

        Assert.Equal("kw", props.Keywords);
        Assert.Equal("abstract", props.Comments);
    }

    [Fact]
    public void UnsetCoreProperties_ReadBackAsNull()
    {
        var doc = WordDocument.Create();
        doc.Properties(p => { p.Title = "only title"; });

        using var source = new MemoryStream(Render(doc));
        var props = EngineOptions.Default.DocxLoader().ExtractProperties(source);

        Assert.Equal("only title", props.Title);
        Assert.Null(props.Category);
        Assert.Null(props.Comments);
        Assert.Null(props.LastModifiedBy);
        Assert.Null(props.Revision);
        Assert.Null(props.Version);
    }
}