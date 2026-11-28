using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

public class TablesV2Tests
{
    private static byte[] Render(WordDocument doc)
    {
        var stream = new MemoryStream();
        new OpenXmlDocxSerializer().Serialize(doc, stream);
        return stream.ToArray();
    }

    private static byte[] ExportPdf(WordDocument doc)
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
    public void RoundTrip_TableBorders_EmitsTblBorders()
    {
        var bytes = Render(WordDocument.Create()
            .AddTable(t => t.Borders(WordBorder.Single, WordColor.Black)
                .AddRow("A", "B")));
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var tblBorders = d.MainDocumentPart!.Document!.Body!
            .Descendants<TableBorders>().FirstOrDefault();
        Assert.NotNull(tblBorders);
    }

    [Fact]
    public void RoundTrip_CellShading_EmitsShd()
    {
        var bytes = Render(WordDocument.Create()
            .AddTable(t => t.AddRow(r =>
                r.AddCell(c => { c.Text = "Shaded"; c.ShadeColor = WordColor.FromHex("CCCCCC"); }))));
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var shd = d.MainDocumentPart!.Document!.Body!
            .Descendants<TableCell>().First()
            .Descendants<Shading>().FirstOrDefault();
        Assert.NotNull(shd);
        Assert.Contains("CCCCCC", shd!.Fill!.Value!, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void RoundTrip_RepeatHeader_EmitsTblHeader()
    {
        var bytes = Render(WordDocument.Create()
            .AddTable(t => t.RepeatHeader()
                .AddRow("Header1", "Header2")
                .AddRow("Data1", "Data2")));
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var firstRow = d.MainDocumentPart!.Document!.Body!
            .Descendants<TableRow>().First();
        var tblHeader = firstRow.Descendants<TableRowProperties>()
            .SelectMany(p => p.Descendants<TableHeader>())
            .FirstOrDefault();
        Assert.NotNull(tblHeader);
    }

    [Fact]
    public void RoundTrip_ColSpan_EmitsGridSpan()
    {
        var bytes = Render(WordDocument.Create()
            .AddTable(t => t.AddRow(r =>
            {
                r.AddCell(c => { c.Text = "Wide"; c.ColSpan = 2; });
            }).AddRow("A", "B")));
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var gridSpan = d.MainDocumentPart!.Document!.Body!
            .Descendants<TableCell>().First()
            .Descendants<GridSpan>().FirstOrDefault();
        Assert.NotNull(gridSpan);
        Assert.Equal(2, gridSpan!.Val!.Value);
    }

    [Fact]
    public void RoundTrip_ColumnWidths_EmitsGridColumns()
    {
        var bytes = Render(WordDocument.Create()
            .AddTable(t => t.ColumnWidths(100, 200)
                .AddRow("Narrow", "Wide")));
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var gridCols = d.MainDocumentPart!.Document!.Body!
            .Descendants<TableGrid>().First()
            .Descendants<GridColumn>().ToList();
        Assert.Equal(2, gridCols.Count);
        // The widths should differ (100 vs 200 → different twip values).
        Assert.NotEqual(gridCols[0].Width!.Value, gridCols[1].Width!.Value);
    }

    [Fact]
    public void Pdf_TableBorders_ProducesValidOutput()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddTable(t => t.Borders(WordBorder.Single)
                .AddRow("A", "B").AddRow("1", "2")));
        AssertPdfHeader(bytes);
    }

    [Fact]
    public void BackCompat_v1_TableApi_StillWorks()
    {
        var bytes = Render(WordDocument.Create()
            .AddTable(t => t.AddRow("a", "b").AddRow("c", "d")));
        Assert.NotEmpty(bytes);
    }
}
