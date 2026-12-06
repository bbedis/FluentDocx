using DocumentFormat.OpenXml.Packaging;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Operations;

/// <summary>
/// Covers <see cref="DocumentSplitter"/> — dividing a document at its section breaks.
/// </summary>
public class DocumentSplitterTests
{
    private static byte[] Render(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(doc, ms);
        return ms.ToArray();
    }

    [Fact]
    public void SplitBySection_OnePartPerSectionBreak()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("first");
        doc.AddSection();
        doc.AddParagraph("second");
        doc.AddSection();
        doc.AddParagraph("third");

        var parts = doc.SplitBySection();

        Assert.Equal(3, parts.Count);
        Assert.Equal("first", parts[0].Elements.OfType<WordParagraph>().Single().Text);
        Assert.Equal("second", parts[1].Elements.OfType<WordParagraph>().Single().Text);
        Assert.Equal("third", parts[2].Elements.OfType<WordParagraph>().Single().Text);
    }

    [Fact]
    public void SplitBySection_NoBreaks_YieldsASinglePart()
    {
        var doc = WordDocument.Create().AddParagraph("only").AddParagraph("content");

        var parts = doc.SplitBySection();

        Assert.Single(parts);
        Assert.Equal(2, parts[0].Elements.Count);
    }

    [Fact]
    public void SplitBySection_DoesNotCarryTheBreakAcross()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("a");
        doc.AddSection();
        doc.AddParagraph("b");

        var parts = doc.SplitBySection();

        // A section break between two parts would mean nothing, so no part carries one.
        Assert.All(parts, part => Assert.Empty(part.Elements.OfType<WordSection>()));
    }

    [Fact]
    public void SplitBySection_CopiesContentButNotStylesOrPageContent()
    {
        var doc = WordDocument.Create()
            .Style("Title", s => s.Bold = true)
            .Header(h => h.Text("header"))
            .AddParagraph("a");
        doc.AddSection();
        doc.AddParagraph("b");

        var parts = doc.SplitBySection();

        Assert.All(parts, part =>
        {
            Assert.Empty(part.Model.Styles);
            Assert.Null(part.Model.HeaderContent);
        });
    }

    [Fact]
    public void SplitBySection_PartsAreIndependentCopies()
    {
        var doc = WordDocument.Create().AddParagraph("shared").AddSection().AddParagraph("other");

        var parts = doc.SplitBySection();
        parts[0].AddParagraph("appended to the first part only");

        Assert.Equal(2, parts[0].Elements.Count);
        Assert.Single(parts[1].Elements);

        // The source is untouched: paragraph, break, paragraph.
        Assert.Equal(3, doc.Elements.Count);
    }

    [Fact]
    public void SplitBySection_PartsCarryTheDocumentsStrategies()
    {
        // A part saved later must use the same writer as its source, or a batch would
        // silently fall back to the default serializer.
        var doc = WordDocument.Create(
            EngineOptions.Default with { Docx = () => new MarkerDocxSerializer("part") });
        doc.AddParagraph("a");
        doc.AddSection();
        doc.AddParagraph("b");

        var parts = doc.SplitBySection();
        var path = Path.GetTempFileName() + ".docx";
        try
        {
            parts[1].SaveAs(path);
            Assert.Equal("part", File.ReadAllText(path));
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void SplitBySection_PartsSerializeToValidDocx()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("first");
        doc.AddSection();
        doc.AddParagraph("second");

        foreach (var part in doc.SplitBySection())
        {
            using var d = WordprocessingDocument.Open(new MemoryStream(Render(part)), false);
            Assert.NotNull(d.MainDocumentPart!.Document!.Body!);
        }
    }

    [Fact]
    public void SplitBySection_Null_Throws()
    {
        WordDocument? doc = null;
        Assert.Throws<ArgumentNullException>(() => DocumentSplitter.SplitBySection(doc!));
    }

    /// <summary>Writes a fixed marker, so a test can prove which strategy a part used.</summary>
    private sealed class MarkerDocxSerializer(string marker) : IDocxSerializer
    {
        public void Serialize(WordDocument doc, Stream target)
        {
            ArgumentNullException.ThrowIfNull(doc);
            ArgumentNullException.ThrowIfNull(target);
            using var writer = new StreamWriter(target);
            writer.Write(marker);
        }
    }
}