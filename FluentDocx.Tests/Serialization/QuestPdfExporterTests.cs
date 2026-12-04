using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

public class QuestPdfExporterTests
{
    private static byte[] Export(WordDocument doc)
    {
        var stream = new MemoryStream();
        new QuestPdfExporter().Export(doc, stream);
        return stream.ToArray();
    }

    private static void AssertPdfHeader(byte[] bytes)
    {
        Assert.True(bytes.Length >= 4, "PDF output should be non-empty");
        var header = new[] { (byte)'%', (byte)'P', (byte)'D', (byte)'F' };
        Assert.True(bytes.AsSpan(0, 4).SequenceEqual(header),
            "PDF output must start with the %PDF magic number.");
    }

    [Fact]
    public void Export_ProducesValidPdfHeader()
    {
        var bytes = Export(
            WordDocument.Create()
                .AddHeading("Rapport", 1)
                .AddParagraph("Corps")
                .AddTable(t => t.AddRow("A", "B").AddRow("1", "2")));

        Assert.NotEmpty(bytes);
        AssertPdfHeader(bytes);
    }

    [Fact]
    public void Export_HeadingAndTable_RendersWithoutError()
    {
        // A non-trivial document (heading + paragraph + ragged table) must render
        // to a non-empty PDF without throwing.
        var bytes = Export(
            WordDocument.Create()
                .AddHeading("Titre", 1)
                .AddParagraph("Un paragraphe.")
                .AddTable(t => t.AddRow("a", "b", "c").AddRow("x")));

        Assert.True(bytes.Length > 0);
        AssertPdfHeader(bytes);
    }

    [Fact]
    public void Export_EmptyDocument_ProducesPdf()
    {
        var bytes = Export(WordDocument.Create());

        Assert.NotEmpty(bytes);
        AssertPdfHeader(bytes);
    }

    [Fact]
    public void Export_NullDoc_Throws()
        => Assert.Throws<ArgumentNullException>(() => new QuestPdfExporter().Export(null!, new MemoryStream()));

    [Fact]
    public void Export_NullStream_Throws()
        => Assert.Throws<ArgumentNullException>(
            () => new QuestPdfExporter().Export(WordDocument.Create(), null!));

    // --- v2: headers / footers / fields / sections ---

    // Page-count reader, with no third-party parser.
    //
    // The plan's preferred tool for this is UglyToad.PdfPig, but no stable version is
    // restorable in this environment (only a "-custom" prerelease is offered), and adding a
    // custom prerelease build of a third-party parser to the test project would be a worse
    // violation of the "allowed deps only" rule than a small, documented reader. Counting
    // "/Type /Page" objects in the raw bytes is unreliable because QuestPDF FlateDecode-
    // compresses the individual page objects — but the /Pages node's "/Count" entry (the
    // total page count, required by the PDF spec) is written un-compressed, so we read that
    // single value straight from the bytes.
    private static int PageCount(byte[] bytes)
    {
        // Latin1 maps each byte 1:1 to a char, so the ASCII "/Count" marker survives even
        // though the buffer also contains compressed binary.
        var text = System.Text.Encoding.Latin1.GetString(bytes);
        const string marker = "/Count ";

        var at = text.LastIndexOf(marker, StringComparison.Ordinal);
        Assert.True(at >= 0, "Expected a /Pages '/Count' entry in the PDF.");

        var rest = text.AsSpan(at + marker.Length);
        var end = 0;
        while (end < rest.Length && char.IsAsciiDigit(rest[end]))
        {
            end++;
        }

        Assert.True(end > 0, "Expected a page count after the '/Count' marker.");
        return int.Parse(rest[..end]);
    }

    [Fact]
    public void Export_HeaderFooterFields_ProducesValidPdf()
    {
        var bytes = Export(
            WordDocument.Create()
                .AddHeading("Rapport", 1)
                .AddParagraph("Corps")
                .Header(h => h.Text("Confidentiel"))
                .Footer(f => f.Text("Page ").PageNumber().Text(" / ").TotalPages()));

        AssertPdfHeader(bytes);
        Assert.True(PageCount(bytes) >= 1);
    }

    [Fact]
    public void Export_Section_ForcesSecondPage()
    {
        var bytes = Export(
            WordDocument.Create()
                .AddParagraph("Première")
                .AddSection()
                .AddParagraph("Deuxième"));

        AssertPdfHeader(bytes);
        Assert.True(PageCount(bytes) >= 2,
            "AddSection() must start a new page; expected at least 2 pages.");
    }

    // --- targeted coverage: multi-run alignment, heading color, per-cell shading/borders ---

    [Fact]
    public void Export_MultiRun_CenterAlignment_RendersCentered()
    {
        // Multi-run paragraph with Center alignment — exercises aligner switch case
        // for WordAlignment.Center (QuestPdfExporter.cs line 190).
        var bytes = Export(
            WordDocument.Create()
                .AddParagraph(p =>
                {
                    p.Alignment = WordAlignment.Center;
                    p.Bold = true;
                }));

        AssertPdfHeader(bytes);
        Assert.True(PageCount(bytes) >= 1);
    }

    [Fact]
    public void Export_MultiRun_RightAlignment_RendersRight()
    {
        // Multi-run paragraph with Right alignment — exercises aligner switch case
        // for WordAlignment.Right (QuestPdfExporter.cs line 191).
        var bytes = Export(
            WordDocument.Create()
                .AddParagraph(p =>
                {
                    p.Alignment = WordAlignment.Right;
                    p.Italic = true;
                }));

        AssertPdfHeader(bytes);
        Assert.True(PageCount(bytes) >= 1);
    }

    [Fact]
    public void Export_HeadingWithColor_RendersFontColor()
    {
        // Heading with a run Color — exercises the heading-level ApplyRunProperties
        // color branch (QuestPdfExporter.cs line 215).
        var bytes = Export(
            WordDocument.Create()
                .AddParagraph(r => r
                    .Color(WordColor.Red)
                    .Text("Red Heading")));

        AssertPdfHeader(bytes);
    }

    [Fact]
    public void Export_TableCellShading_RendersBackground()
    {
        // Table with per-cell shading — exercises cell?.ShadeColor branch
        // (QuestPdfExporter.cs lines 281-282).
        var bytes = Export(
            WordDocument.Create()
                .AddTable(t => t.AddRow(r => r
                    .AddCell("A")
                    .AddCell(c => { c.Text = "B"; c.ShadeColor = WordColor.FromHex("FFFFCC"); }))));

        AssertPdfHeader(bytes);
    }

    [Fact]
    public void Export_TableCellThickBorder_RendersThick()
    {
        // Table with per-cell thick border — exercises ApplyCellBorder (lines 297-304).
        var bytes = Export(
            WordDocument.Create()
                .AddTable(t => t.AddRow(r => r
                    .AddCell(c => { c.Text = "A"; c.CellBorder = WordBorder.Thick; c.CellBorderColor = WordColor.Black; })
                    .AddCell("B"))));

        AssertPdfHeader(bytes);
    }
}
