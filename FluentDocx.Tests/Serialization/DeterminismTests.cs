using System.Security.Cryptography;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// E.0 — deterministic serialisation, the prerequisite for signatures. Two saves
/// of the same logical document must be identical by SHA-256, and the result must
/// still open and round-trip through <c>Load</c>.
/// </summary>
/// <remarks>
/// <para>
/// The churn the SDK introduced was all <em>per-save</em>: a random relationship
/// id per part, a random GUID in the core-properties part's name, and the live
/// DOS timestamp. Two saves in one process therefore exercise every source — a
/// second process cannot introduce churn the first did not, because none of it is
/// process-scoped. That is why these tests measure two saves in-process and the
/// cross-process identity follows from the same fix rather than from a fragile
/// subprocess build in the suite.
/// </para>
/// </remarks>
public class DeterminismTests
{
    private static byte[] Render(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(doc, ms);
        return ms.ToArray();
    }

    private static string Sha(byte[] bytes) => Convert.ToHexString(SHA256.HashData(bytes));

    /// <summary>A document that touches every part the serializer can create.</summary>
    private static WordDocument Rich()
    {
        var doc = WordDocument.Create();
        doc.Header(h => h.Text("top"));
        doc.Footer(f => f.Text("bottom"));
        doc.Style("MyStyle", s => s.Bold = true);
        doc.AddHeading("Head", 1);
        doc.AddParagraph(p => { p.Text = "body"; p.StyleName = "MyStyle"; });
        doc.AddBullet("item");
        doc.AddHyperlink("link", "https://example.com");
        doc.AddFootnote("note");
        doc.AddComment("comment");
        doc.AddTable(t => t.AddRow("a", "b"));
        return doc;
    }

    [Fact]
    public void TwoSaves_RichDocument_AreByteIdentical()
    {
        Assert.Equal(Sha(Render(Rich())), Sha(Render(Rich())));
    }

    [Fact]
    public void TwoSaves_DocumentWithProperties_AreByteIdentical()
    {
        // Setting properties makes the SDK write the core-properties part, whose
        // name carries a random GUID and whose relationship id is random — the
        // churn that only appears with properties, and the reason this is its own
        // test rather than a fold-in of the one above.
        var doc = WordDocument.Create();
        doc.Properties(p => { p.Title = "T"; p.Author = "A"; p.Keywords = "k"; });
        doc.AddParagraph("body");

        Assert.Equal(Sha(Render(doc)), Sha(Render(doc)));
    }

    [Fact]
    public void TwoSaves_SavedToDisk_AreByteIdentical()
    {
        // The file path routes through the same serializer; pin that it too is
        // deterministic, not just the in-memory stream.
        var pathA = Path.Combine(Path.GetTempPath(), $"fdx-det-a-{Guid.NewGuid():N}.docx");
        var pathB = Path.Combine(Path.GetTempPath(), $"fdx-det-b-{Guid.NewGuid():N}.docx");
        try
        {
            WordDocument.Create(pathA).AddParagraph("same").Save();
            WordDocument.Create(pathB).AddParagraph("same").Save();

            Assert.Equal(Sha(File.ReadAllBytes(pathA)), Sha(File.ReadAllBytes(pathB)));
        }
        finally
        {
            File.Delete(pathA);
            File.Delete(pathB);
        }
    }

    [Fact]
    public void DeterministicDocument_RoundTripsThroughLoad()
    {
        // Determinism must not cost content: the repackaged package still opens
        // and the model survives the round-trip.
        var doc = Rich();
        var bytes = Render(doc);

        using var source = new MemoryStream(bytes);
        var loaded = WordDocument.Load(source);

        Assert.NotEmpty(loaded.Elements);

        // The link survives; its URL is whatever the URI normaliser makes of it
        // (a bare host gains a trailing slash), so the assertion is on the host,
        // not the exact string.
        var link = Assert.Single(loaded.Elements.OfType<WordHyperlink>());
        Assert.StartsWith("https://example.com", link.Url);

        Assert.NotEmpty(loaded.Elements.OfType<WordFootnote>());
        Assert.NotEmpty(loaded.Elements.OfType<WordComment>());
    }

    [Fact]
    public void DeterministicDocumentWithProperties_RoundTripsProperties()
    {
        var doc = WordDocument.Create();
        doc.Properties(p => { p.Title = "T"; p.Author = "A"; });
        doc.AddParagraph("body");

        using var source = new MemoryStream(Render(doc));
        var props = EngineOptions.Default.DocxLoader().ExtractProperties(source);

        Assert.Equal("T", props.Title);
        Assert.Equal("A", props.Author);
    }

    [Fact]
    public void DeterministicDocument_IsSchemaValid()
    {
        var doc = Rich();

        using var ms = new MemoryStream(Render(doc));
        using var word = WordprocessingDocument.Open(ms, false);
        var errors = new OpenXmlValidator().Validate(word.MainDocumentPart!).Select(e => e.Description).ToList();

        Assert.Empty(errors);
    }
}