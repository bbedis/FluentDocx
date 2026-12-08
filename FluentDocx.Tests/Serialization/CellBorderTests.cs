using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// Per-side cell borders, and the rule that a cell carries one <c>w:tcPr</c> — v7 phase D2.6.
/// </summary>
/// <remarks>
/// <para>
/// The supplied template draws its dividers as per-<em>cell</em> borders: a rule on one side of
/// a cell and nothing on the rest. <c>WordCell.CellBorder</c> alone could not do that — it drew
/// the same border on all four sides.
/// </para>
/// <para>
/// Building this also surfaced that a cell was given up to three separate <c>w:tcPr</c>
/// elements — one for the span, one for the shading and one for the borders. A cell carrying
/// all three was a document the schema rejects, and no earlier test noticed.
/// </para>
/// </remarks>
public class CellBorderTests
{
    private static byte[] Render(WordDocument doc)
    {
        var stream = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(doc, stream);
        return stream.ToArray();
    }

    /// <summary>The single table's emitted cell borders.</summary>
    private static List<TableCellBorders> BordersOf(WordDocument doc)
    {
        using var package = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        return package.MainDocumentPart!.Document!.Body!
            .Descendants<TableCellBorders>().ToList();
    }

    private static string? Val(BorderType border) => border.Val?.ToString()?.ToLowerInvariant();

    [Fact]
    public void CellBorder_NamedSideOnly_EmitsThatSideAndNilElsewhere()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow(row => row.AddCell(c =>
            c.Borders(WordBorderSide.Top, WordBorder.Single))));

        var borders = Assert.Single(BordersOf(doc));

        Assert.Equal("single", Val(borders.TopBorder!));
        Assert.Equal("nil", Val(borders.LeftBorder!));
        Assert.Equal("nil", Val(borders.BottomBorder!));
        Assert.Equal("nil", Val(borders.RightBorder!));
    }

    [Fact]
    public void CellBorder_BottomOnly_EmitsBottomAndNilElsewhere()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow(row => row.AddCell(c =>
            c.Borders(WordBorderSide.Bottom, WordBorder.Double, WordColor.Blue))));

        var borders = Assert.Single(BordersOf(doc));

        Assert.Equal("double", Val(borders.BottomBorder!));
        Assert.Equal("0000FF", borders.BottomBorder!.Color!.Value);
        Assert.Equal("nil", Val(borders.TopBorder!));
    }

    [Fact]
    public void CellBorder_NamingTwoSides_EmitsBothAndNilElsewhere()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow(row => row.AddCell(c =>
            c.Borders(WordBorderSide.Top | WordBorderSide.Bottom, WordBorder.Single))));

        var borders = Assert.Single(BordersOf(doc));

        Assert.Equal("single", Val(borders.TopBorder!));
        Assert.Equal("single", Val(borders.BottomBorder!));
        Assert.Equal("nil", Val(borders.LeftBorder!));
        Assert.Equal("nil", Val(borders.RightBorder!));
    }

    [Fact]
    public void CellBorder_AllSidesCall_StillDrawsEverySide()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow(row => row.AddCell(c => c.CellBorder = WordBorder.Single)));

        var borders = Assert.Single(BordersOf(doc));

        Assert.Equal("single", Val(borders.TopBorder!));
        Assert.Equal("single", Val(borders.LeftBorder!));
        Assert.Equal("single", Val(borders.BottomBorder!));
        Assert.Equal("single", Val(borders.RightBorder!));
    }

    [Fact]
    public void CellBorder_NamedSideWinsOverTheAllSidesFallback()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow(row => row.AddCell(c =>
        {
            c.CellBorder = WordBorder.Single;
            c.Borders(WordBorderSide.Top, WordBorder.Double);
        })));

        var borders = Assert.Single(BordersOf(doc));

        Assert.Equal("double", Val(borders.TopBorder!));
        Assert.Equal("single", Val(borders.BottomBorder!));
    }

    [Fact]
    public void CellBorder_NoBorderAtAll_EmitsNoCellBorders()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow(row => row.AddCell("plain")));

        Assert.Empty(BordersOf(doc));
    }

    [Fact]
    public void CellBorder_ThickIsDrawnHeavierThanSingle()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow(row => row.AddCell(c =>
        {
            c.Borders(WordBorderSide.Top, WordBorder.Single);
            c.Borders(WordBorderSide.Bottom, WordBorder.Thick);
        })));

        var borders = Assert.Single(BordersOf(doc));

        Assert.True(borders.BottomBorder!.Size!.Value > borders.TopBorder!.Size!.Value);
    }

    [Fact]
    public void Cell_Properties_AreEmittedOncePerCell()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow(row => row.AddCell(c =>
        {
            // Span, shading and border together — the combination that used to emit three.
            c.ColSpan = 2;
            c.ShadeColor = WordColor.FromHex("DDCCBB");
            c.Borders(WordBorderSide.Top, WordBorder.Single);
            c.VerticalAlignment = WordVerticalAlignment.Center;
        })));

        using var package = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var cell = package.MainDocumentPart!.Document!.Body!
            .Descendants<TableCell>().Single();

        var properties = Assert.Single(cell.Elements<TableCellProperties>());

        // CT_TcPr is a sequence: gridSpan, tcBorders, shd, vAlign.
        Assert.Equal(
            ["gridSpan", "tcBorders", "shd", "vAlign"],
            properties.ChildElements.Select(child => child.LocalName));
    }

    [Fact]
    public void CellBorder_NoSideNamed_Throws()
        => Assert.Throws<ArgumentOutOfRangeException>(
            () => new WordCell("x").Borders(WordBorderSide.None, WordBorder.Single));

    [Fact]
    public void CellBorder_InsideSideNamed_Throws()
        => Assert.Throws<ArgumentOutOfRangeException>(
            () => new WordCell("x").Borders(WordBorderSide.InsideHorizontal, WordBorder.Single));
}