using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// D3.3 — table geometry: row height, cell margins, table style and vertical
/// merge. Each property is asserted against the emitted XML, the two-axis span
/// is checked against the ECMA-376 validator, and each round-trips through
/// <c>Load</c>.
/// </summary>
public class TableGeometryTests
{
    private static byte[] Render(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(doc, ms);
        return ms.ToArray();
    }

    #region Row height

    [Fact]
    public void RowHeight_EmitsWTrHeightWithAtLeastRule()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow(r => { r.RowHeight = 20; r.AddCell("tall"); }));

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var height = d.MainDocumentPart!.Document!.Body!
            .Descendants<TableRowHeight>().Single();

        // A minimum, not a fixed height: 20 pt → 400 twips under atLeast.
        Assert.Equal(400U, height.Val?.Value);
        Assert.Equal("atLeast", height.HeightType?.ToString());
    }

    [Fact]
    public void RowHeight_PrecedesTableHeaderInOneTrPr()
    {
        // CT_TrPr is a sequence: trHeight, then tblHeader — one w:trPr carries both.
        var doc = WordDocument.Create();
        doc.AddTable(t =>
        {
            t.AddRow(r => { r.RowHeight = 20; r.AddCell("head"); });
            t.RepeatHeader();
        });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var trPr = d.MainDocumentPart!.Document!.Body!
            .Descendants<TableRowProperties>().Single();

        Assert.Equal(["trHeight", "tblHeader"], trPr.ChildElements.Select(e => e.LocalName));
    }

    #endregion

    #region Cell margins

    [Fact]
    public void CellMargins_EmitWTableCellMarPerSide()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t =>
        {
            t.CellMargins = new WordCellMargins { Top = 6, Bottom = 6, Left = 10.8, Right = 10.8 };
            t.AddRow("a", "b");
        });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var mar = d.MainDocumentPart!.Document!.Body!
            .Descendants<TableCellMarginDefault>().Single();

        // Points → twips: 6 pt → 120, 10.8 pt → 216.
        Assert.Equal("120", mar.TopMargin?.Width?.Value);
        Assert.Equal("120", mar.BottomMargin?.Width?.Value);
        Assert.Equal("216", mar.TableCellLeftMargin?.Width?.Value.ToString());
        Assert.Equal("216", mar.TableCellRightMargin?.Width?.Value.ToString());
    }

    [Fact]
    public void CellMargins_UnsetSidesAreNotWritten()
    {
        // "unset" is not "zero" — a side the table did not name is left to the
        // style or the reader's default.
        var doc = WordDocument.Create();
        doc.AddTable(t =>
        {
            t.CellMargins = new WordCellMargins { Top = 6 };
            t.AddRow("a");
        });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var mar = d.MainDocumentPart!.Document!.Body!
            .Descendants<TableCellMarginDefault>().Single();

        Assert.NotNull(mar.TopMargin);
        Assert.Null(mar.BottomMargin);
        Assert.Null(mar.TableCellLeftMargin);
        Assert.Null(mar.TableCellRightMargin);
    }

    [Fact]
    public void NoCellMargins_EmitNothing()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow("a"));

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        Assert.Empty(d.MainDocumentPart!.Document!.Body!.Descendants<TableCellMarginDefault>());
    }

    #endregion

    #region Table style

    [Fact]
    public void StyleName_EmitsWTableStyleAsTheFirstTblPrChild()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t =>
        {
            t.StyleName = "Boxed";
            t.AddRow("a");
        });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var tblPr = d.MainDocumentPart!.Document!.Body!
            .Descendants<TableProperties>().First();

        Assert.Equal("Boxed", tblPr.TableStyle?.Val?.Value);
        // CT_TblPr is a sequence: tblStyle precedes tblBorders.
        Assert.Equal("tblStyle", tblPr.ChildElements.First().LocalName);
    }

    [Fact]
    public void AStyleATableReferences_IsWrittenAsATableStyle()
    {
        // A table style *is* a named style — the same registry, written with the
        // type its reference asks for.
        var doc = WordDocument.Create();
        doc.Style("Boxed", s => s.Bold = true);
        doc.Style("Body", s => s.Italic = true);
        doc.AddTable(t => { t.StyleName = "Boxed"; t.AddRow("a"); });
        doc.AddParagraph(p => { p.Text = "x"; p.StyleName = "Body"; });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var styles = d.MainDocumentPart!.StyleDefinitionsPart!.Styles!;

        var boxed = styles.Elements<Style>().Single(s => s.StyleId == "Boxed");
        var body = styles.Elements<Style>().Single(s => s.StyleId == "Body");

        Assert.Equal("table", boxed.Type?.ToString());
        Assert.Equal("paragraph", body.Type?.ToString());
    }

    #endregion

    #region Vertical merge

    [Fact]
    public void RowSpan_PairsRestartWithContinuationsAcrossRows()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t
            .AddRow(r => r.AddCell(c => { c.Text = "A"; c.RowSpan = 2; }).AddCell("B"))
            .AddRow(r => r.AddCell("C")));

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var rows = d.MainDocumentPart!.Document!.Body!.Descendants<TableRow>().ToList();

        Assert.Equal(2, rows.Count);

        var anchor = rows[0].Elements<TableCell>().First();
        Assert.Equal("restart", anchor.Descendants<VerticalMerge>().Single().Val?.ToString());

        // The row below carries a continuation at the merged column, and its own
        // content flows into the column the merge does not cover.
        var below = rows[1].Elements<TableCell>().ToList();
        Assert.Equal(2, below.Count);
        Assert.Null(below[0].Descendants<VerticalMerge>().Single().Val?.ToString()); // no value = continue
        Assert.Contains(below[1].Descendants<Text>(), t => t.Text == "C");
    }

    [Fact]
    public void RowSpan_AcrossARaggedRowInsertsAContinuationWithoutShiftingContent()
    {
        // The anchor's row is wider than the row below: the continuation is
        // inserted at the merged column and the lower row's cell keeps its place.
        var doc = WordDocument.Create();
        doc.AddTable(t => t
            .AddRow(r => r.AddCell(c => { c.Text = "A"; c.RowSpan = 2; }).AddCell("B").AddCell("C"))
            .AddRow(r => r.AddCell(c => { c.Text = "D"; c.ColSpan = 2; })));

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var rows = d.MainDocumentPart!.Document!.Body!.Descendants<TableRow>().ToList();
        var below = rows[1].Elements<TableCell>().ToList();

        Assert.Equal(2, below.Count);
        Assert.NotNull(below[0].Descendants<VerticalMerge>().FirstOrDefault());
        Assert.Equal(2, below[1].Descendants<GridSpan>().Single().Val?.Value);
    }

    [Fact]
    public void RowSpan_BeyondTheTableEndStopsAtTheLastRow()
    {
        // A span that reaches past the table's last row is clamped: continuations
        // exist only for rows that exist, and no rows are invented.
        var doc = WordDocument.Create();
        doc.AddTable(t => t
            .AddRow(r => r.AddCell(c => { c.Text = "A"; c.RowSpan = 5; }).AddCell("B"))
            .AddRow(r => r.AddCell("C")));

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var rows = d.MainDocumentPart!.Document!.Body!.Descendants<TableRow>().ToList();

        Assert.Equal(2, rows.Count); // not five
        Assert.Equal(2, rows[1].Elements<TableCell>().Count()); // continuation + C
        Assert.NotNull(rows[1].Elements<TableCell>().First().Descendants<VerticalMerge>().FirstOrDefault());
    }

    [Fact]
    public void ColSpanAndRowSpanOnDifferentCells_AreSchemaValid()
    {
        // The plan's verification: a table carrying both spans produces a grid
        // the ECMA-376 validator accepts.
        var doc = WordDocument.Create();
        doc.AddTable(t => t
            .AddRow(r => r.AddCell(c => { c.Text = "A"; c.RowSpan = 2; }).AddCell("B").AddCell("C"))
            .AddRow(r => r.AddCell(c => { c.Text = "D"; c.ColSpan = 2; })));

        using var ms = new MemoryStream(Render(doc));
        using var word = WordprocessingDocument.Open(ms, false);
        var errors = new OpenXmlValidator().Validate(word.MainDocumentPart!).Select(e => e.Description).ToList();

        Assert.Empty(errors);
    }

    [Fact]
    public void ContinuationCells_CarryAnEmptyParagraph()
    {
        // Word's own files carry an empty paragraph in a continuation cell; the
        // empty cell keeps the document well-formed.
        var doc = WordDocument.Create();
        doc.AddTable(t => t
            .AddRow(r => r.AddCell(c => { c.Text = "A"; c.RowSpan = 2; }))
            .AddRow(r => r.AddCell("B")));

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var continuation = d.MainDocumentPart!.Document!.Body!
            .Descendants<TableRow>().Skip(1).First().Elements<TableCell>().First();

        Assert.NotNull(continuation.Descendants<Paragraph>().Single());
    }

    #endregion

    #region Round-trip

    [Fact]
    public void RoundTrip_TableGeometry_ReadBackThroughLoad()
    {
        var doc = WordDocument.Create();
        doc.Style("Boxed", s => s.Bold = true);
        doc.AddTable(t =>
        {
            t.StyleName = "Boxed";
            t.CellMargins = new WordCellMargins { Top = 6, Left = 10.8 };
            t.AddRow(r => { r.RowHeight = 20; r.AddCell(c => { c.Text = "A"; c.RowSpan = 2; }).AddCell("B"); });
            t.AddRow(r => r.AddCell("C"));
        });

        using var source = new MemoryStream(Render(doc));
        var loaded = WordDocument.Load(source);
        var table = loaded.Elements.OfType<WordTable>().Single();

        Assert.Equal("Boxed", table.StyleName);
        Assert.Equal(6, table.CellMargins?.Top);
        Assert.Equal(10.8, table.CellMargins?.Left);
        Assert.Null(table.CellMargins?.Bottom);

        Assert.Equal(20, table.Rows[0].RowHeight);
        Assert.Equal(2, table.Rows[0].Cells[0].RowSpan);

        // The continuation below loads as an ordinary empty cell — the span lives
        // on the anchor, which is what the model states.
        Assert.Equal(string.Empty, table.Rows[1].Cells[0].Text);
        Assert.Equal(1, table.Rows[1].Cells[0].RowSpan);
    }

    #endregion
}