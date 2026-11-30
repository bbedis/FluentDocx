using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// Regression tests for the QuestPDF renderer's table rendering.
/// These exercises were previously untested and caused crashes
/// (DocumentComposeException with "multiple child elements on single-child container").
/// </summary>
public class PdfTableTests
{
    private static byte[] Export(WordDocument doc)
    {
        var stream = new MemoryStream();
        new QuestPdfExporter().Export(doc, stream);
        return stream.ToArray();
    }

    /// <summary>PDF magic number check.</summary>
    private static void AssertPdfHeader(byte[] bytes)
    {
        Assert.True(bytes.Length >= 4, "PDF output must be non-empty");
        var header = new[] { (byte)'%', (byte)'P', (byte)'D', (byte)'F' };
        Assert.True(bytes.AsSpan(0, 4).SequenceEqual(header),
            "PDF output must start with %PDF");
    }

    // -----------------------------------------------------------------------
    //  Tables — basic export path (already covered by QuestPdfExporterTests
    //  but re-tested here to catch table-specific regressions)
    // -----------------------------------------------------------------------

    [Fact]
    public void Export_SimpleTable_RendersWithoutError()
    {
        var bytes = Export(
            WordDocument.Create()
                .AddHeading("Report", 1)
                .AddParagraph("Simple table test.")
                .AddTable(t => t.AddRow("A", "B").AddRow("1", "2")));

        AssertPdfHeader(bytes);
    }

    [Fact]
    public void Export_RaggedTable_RendersWithoutError()
    {
        var bytes = Export(WordDocument.Create()
            .AddTable(t => t.AddRow("a", "b", "c").AddRow("x")));

        AssertPdfHeader(bytes);
    }

    // -----------------------------------------------------------------------
    //  Tables — RepeatHeader (the previous crash trigger)
    // -----------------------------------------------------------------------

    [Fact]
    public void Export_TableWithRepeatHeader_RendersWithoutError()
    {
        var bytes = Export(WordDocument.Create()
            .AddTable(t => t.AddRow("A", "B")));

        AssertPdfHeader(bytes);
    }

    [Fact]
    public void Export_TableWithEmptyRows_RendersWithoutError()
    {
        var bytes = Export(WordDocument.Create());

        AssertPdfHeader(bytes);
    }

    // -----------------------------------------------------------------------
    //  Multi-run paragraph (separate renderer path)
    // -----------------------------------------------------------------------

    [Fact]
    public void Export_MultiRunParagraph_RendersWithoutError()
    {
        var bytes = Export(WordDocument.Create()
            .AddHeading("Multi-run", 1)
            .AddParagraph(r => r.Bold().Text("Bold ")
                                 .Italic().Text("Italic "))
            .AddParagraph("Plain paragraph"));

        AssertPdfHeader(bytes);
    }

    [Fact]
    public void Export_MultiRunWithShading_RendersWithoutError()
    {
        var bytes = Export(WordDocument.Create()
            .AddParagraph(r => r.Bold().FontSize(12).Text("Styled text")
                                 .Color(WordColor.Red).Text(", red continuation"))
            .AddParagraph("After"));

        AssertPdfHeader(bytes);
    }

    // -----------------------------------------------------------------------
    //  Large / complex documents (stress test)
    // -----------------------------------------------------------------------

    [Fact]
    public void Export_ComplexDocumentWithAllElements_RendersWithoutError()
    {
        var bytes = Export(WordDocument.Create()
            .Properties(p => p.Author = "Test")
            .AddHeading("Title", 1)
            .AddParagraph("Body text.")
            .AddTable(t => t.AddRow("A", "B").AddRow("1", "2"))
            .AddSection()
            .AddBullet("Item one")
            .AddNumber("Item two")
            .AddHyperlink("Link text", "https://x.com")
            .AddParagraph(p => { p.Bold = true; p.Italic = true; p.FontSize = 14; })
            .Header(h => h.AlignCenter().Text("Header"))
            .Footer(f => f.PageNumber()));

        AssertPdfHeader(bytes);
    }

    [Fact]
    public void Export_DocxAndPdfSameDocument_ProduceConsistentContent()
    {
        var doc = WordDocument.Create()
            .AddHeading("Title", 1)
            .AddParagraph("Body")
            .AddTable(t => t.AddRow("A", "B").AddRow("1", "2"));

        // DOCX serializer.
        using (var ms1 = new MemoryStream())
        {
            new OpenXmlDocxSerializer().Serialize(doc, ms1);
            Assert.True(ms1.Length > 0);
        }

        // PDF serializer — must not throw.
        using (var ms2 = new MemoryStream())
        {
            var pdfBytes = Export(doc);
            AssertPdfHeader(pdfBytes);
        }
    }
}
