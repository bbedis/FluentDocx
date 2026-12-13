using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// D4.3 — table formatting additions: cell width, table alignment, autofit and
/// tab-stop leaders. Each property is asserted against the emitted XML in
/// sequence position, and each round-trips through <c>Load</c>.
/// </summary>
public class TableFormattingTailTests
{
    private static byte[] Render(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(doc, ms);
        return ms.ToArray();
    }

    #region Cell width

    [Fact]
    public void CellWidth_EmitsWtcW()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow(r => r.AddCell(c => { c.Text = "x"; c.Width = 72; })));

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var width = d.MainDocumentPart!.Document!.Body!
            .Descendants<TableCellWidth>().Single();

        Assert.Equal("1440", width.Width?.Value); // 72 pt → 1440 twips
        Assert.Equal("dxa", width.Type?.ToString());
    }

    [Fact]
    public void CellWidth_PrecedesGridSpanInTcPr()
    {
        // CT_TcPr is a sequence: tcW, then gridSpan, then tcBorders, then shd,
        // then vAlign.
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow(r => r.AddCell(c =>
        {
            c.Text = "x";
            c.Width = 72;
            c.ColSpan = 2;
            c.CellBorder = WordBorder.Single;
            c.ShadeColor = WordColor.GrayLight;
            c.VerticalAlignment = WordVerticalAlignment.Center;
        })));

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var tcPr = d.MainDocumentPart!.Document!.Body!
            .Descendants<TableCell>().First().TableCellProperties!;

        Assert.Equal(["tcW", "gridSpan", "tcBorders", "shd", "vAlign"],
            tcPr.ChildElements.Select(e => e.LocalName));
    }

    #endregion

    #region Table alignment and autofit

    [Fact]
    public void TableAlignment_EmitsWjc()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => { t.Alignment = WordTableAlignment.Center; t.AddRow("a"); });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var jc = d.MainDocumentPart!.Document!.Body!
            .Descendants<TableJustification>().Single();

        Assert.Equal("center", jc.Val?.ToString());
    }

    [Theory]
    [InlineData(true, "autofit")]
    [InlineData(false, "fixed")]
    public void Autofit_EmitsTblLayoutWithItsType(bool autofit, string expected)
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => { t.Autofit = autofit; t.AddRow("a"); });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var layout = d.MainDocumentPart!.Document!.Body!
            .Descendants<TableLayout>().Single();

        Assert.Equal(expected, layout.Type?.ToString());
    }

    [Fact]
    public void UnsetAutofit_EmitsNothing()
    {
        // null means "the table did not say" — no layout, Word's default answers.
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow("a"));

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        Assert.Empty(d.MainDocumentPart!.Document!.Body!.Descendants<TableLayout>());
    }

    [Fact]
    public void TblPr_ChildrenAreInCT_TblPrOrder()
    {
        // CT_TblPr is a sequence: tblStyle, jc, tblInd, tblBorders, tblLayout, tblCellMar.
        // The border is named so the sequence is exercised — a table that names no side
        // writes no w:tblBorders at all, and inherits them from the table style.
        var doc = WordDocument.Create();
        doc.Style("Boxed", s => s.Bold = true);
        doc.AddTable(t =>
        {
            t.StyleName = "Boxed";
            t.Alignment = WordTableAlignment.Right;
            t.Indentation = 5;
            t.Borders(WordBorder.Single);
            t.Autofit = false;
            t.CellMargins = new WordCellMargins { Top = 6 };
            t.AddRow("a");
        });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var tblPr = d.MainDocumentPart!.Document!.Body!
            .Descendants<TableProperties>().First();

        Assert.Equal(["tblStyle", "jc", "tblInd", "tblBorders", "tblLayout", "tblCellMar"],
            tblPr.ChildElements.Select(e => e.LocalName));
    }

    [Fact]
    public void TableStatingNoBorders_EmitsNoTblBorders()
    {
        // A table that names no side says nothing about its borders: writing an all-nil
        // block would answer for the table style and erase the lines it draws.
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow("a"));

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        Assert.Empty(d.MainDocumentPart!.Document!.Body!.Descendants<TableBorders>());
    }

    [Fact]
    public void FullyStyledTable_IsSchemaValid()
    {
        var doc = WordDocument.Create();
        doc.Style("Boxed", s => s.Bold = true);
        doc.AddTable(t =>
        {
            t.StyleName = "Boxed";
            t.Alignment = WordTableAlignment.Center;
            t.Autofit = true;
            t.CellMargins = new WordCellMargins { Top = 6, Bottom = 6, Left = 10.8, Right = 10.8 };
            t.Borders(WordBorder.Single);
            t.AddRow(r => r.AddCell(c => { c.Text = "x"; c.Width = 72; }).AddCell("y"));
        });

        using var ms = new MemoryStream(Render(doc));
        using var word = WordprocessingDocument.Open(ms, false);
        var errors = new OpenXmlValidator().Validate(word.MainDocumentPart!).Select(e => e.Description).ToList();

        Assert.Empty(errors);
    }

    #endregion

    #region Tab leader

    [Fact]
    public void TabStopLeader_EmitsWLeader()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p =>
        {
            p.Text = "x";
            p.TabStops.Add(new WordTabStop(200, WordTabAlignment.Right, WordTabLeader.Dot));
        });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var stop = d.MainDocumentPart!.Document!.Body!
            .Descendants<TabStop>().Single();

        Assert.Equal("dot", stop.Leader?.ToString());
    }

    [Fact]
    public void TabStopWithoutLeader_EmitsNoLeader()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p =>
        {
            p.Text = "x";
            p.TabStops.Add(new WordTabStop(200, WordTabAlignment.Right));
        });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var stop = d.MainDocumentPart!.Document!.Body!
            .Descendants<TabStop>().Single();

        Assert.Null(stop.Leader?.Value);
    }

    #endregion

    #region Round-trip

    [Fact]
    public void RoundTrip_TableGeometry_ReadBackThroughLoad()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t =>
        {
            t.Alignment = WordTableAlignment.Center;
            t.Autofit = false;
            t.AddRow(r => r.AddCell(c => { c.Text = "x"; c.Width = 72; }));
        });

        using var source = new MemoryStream(Render(doc));
        var table = WordDocument.Load(source).Elements.OfType<WordTable>().Single();

        Assert.Equal(WordTableAlignment.Center, table.Alignment);
        Assert.False(table.Autofit);
        Assert.Equal(72, table.Rows[0].Cells[0].Width);
    }

    [Fact]
    public void RoundTrip_AutofitTrue_ReadBackAsTrue()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => { t.Autofit = true; t.AddRow("a"); });

        using var source = new MemoryStream(Render(doc));
        var table = WordDocument.Load(source).Elements.OfType<WordTable>().Single();

        Assert.True(table.Autofit);
    }

    [Fact]
    public void RoundTrip_UnsetAutofit_ReadBackAsNull()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow("a"));

        using var source = new MemoryStream(Render(doc));
        var table = WordDocument.Load(source).Elements.OfType<WordTable>().Single();

        Assert.Null(table.Alignment);
        Assert.Null(table.Autofit);
    }

    [Fact]
    public void RoundTrip_TabLeader_ReadBackThroughLoad()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p =>
        {
            p.Text = "x";
            p.TabStops.Add(new WordTabStop(200, WordTabAlignment.Right, WordTabLeader.Underscore));
        });

        using var source = new MemoryStream(Render(doc));
        var paragraph = WordDocument.Load(source).Elements.OfType<WordParagraph>().Single();

        var stop = Assert.Single(paragraph.TabStops);
        Assert.Equal(WordTabLeader.Underscore, stop.Leader);
        Assert.Equal(WordTabAlignment.Right, stop.Alignment);
    }

    #endregion
}