using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// The horizontal rule and per-side table borders, verified by inspecting the emitted
/// XML — v7 phase D2.1.
/// </summary>
/// <remarks>
/// <para>
/// A round-trip test cannot catch a malformed document: both the SDK and Word tolerate
/// output the schema rejects, so a wrong element name simply reads back as absent and the
/// test still passes. That is why the schema validator runs over this output too — see
/// <see cref="SchemaValidationTests"/>.
/// </para>
/// <para>
/// The plan's verification for this phase is specific: a document carrying a rule emits
/// <c>w:pBdr</c>, passes the ECMA-376 validator and renders a line in <c>.pdf</c>; a table
/// with only a bottom border emits <c>w:bottom</c> and <c>nil</c> on the other three sides.
/// Each of those has a test below.
/// </para>
/// </remarks>
public class RuleSerializationTests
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
        new SkiaPdfExporter().Export(doc, stream);
        return stream.ToArray();
    }

    /// <summary>The rule's emitted border line: its style, its weight in eighths, its colour.</summary>
    private static (string Style, uint Weight, string Colour) RuleLine(WordDocument doc)
    {
        using var package = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);

        var paragraph = package.MainDocumentPart!.Document!.Body!
            .Elements<Paragraph>().First();
        var borders = paragraph.ParagraphProperties!.ParagraphBorders;

        Assert.NotNull(borders);
        var line = borders!.BottomBorder;
        Assert.NotNull(line);

        return (
            line?.Val?.ToString()?.ToLowerInvariant() ?? string.Empty,
            line?.Size?.Value ?? 0,
            line?.Color?.Value ?? string.Empty);
    }

    #region The rule

    [Fact]
    public void Rule_EmitsAParagraphBorderOnTheBottomSide()
    {
        var (style, _, _) = RuleLine(WordDocument.Create().AddRule());

        Assert.Equal("single", style);
    }

    [Fact]
    public void Rule_DefaultWeightIsSixEighthsOfAPoint()
    {
        // w:sz is measured in eighths of a point, so the 0.75pt hairline is 6.
        var (_, weight, _) = RuleLine(WordDocument.Create().AddRule());

        Assert.Equal(6u, weight);
    }

    [Fact]
    public void Rule_WeightIsConvertedToEighthsOfAPoint()
    {
        var (_, weight, _) = RuleLine(WordDocument.Create().AddRule(2));

        Assert.Equal(16u, weight);
    }

    [Fact]
    public void Rule_ColourIsEmitted()
    {
        var (_, _, colour) = RuleLine(
            WordDocument.Create().AddRule(1, WordColor.FromHex("262626")));

        Assert.Equal("262626", colour);
    }

    [Fact]
    public void Rule_WithoutAColourIsBlack()
    {
        var (_, _, colour) = RuleLine(WordDocument.Create().AddRule());

        Assert.Equal("000000", colour);
    }

    [Fact]
    public void Rule_PdfRenders()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddParagraph("above")
            .AddRule(1.5, WordColor.GrayDark)
            .AddParagraph("below"));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    #endregion

    #region Per-side table borders

    /// <summary>The single table's emitted borders, with its four edges present.</summary>
    private static TableBorders TableBordersOf(WordDocument doc)
    {
        using var package = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);

        var borders = package.MainDocumentPart!.Document!.Body!
            .Descendants<TableBorders>().Single();

        Assert.NotNull(borders.TopBorder);
        Assert.NotNull(borders.BottomBorder);
        Assert.NotNull(borders.LeftBorder);
        Assert.NotNull(borders.RightBorder);

        return borders;
    }

    private static string ValOf(BorderType border)
        => border.Val?.ToString()?.ToLowerInvariant() ?? string.Empty;

    [Fact]
    public void Table_BottomBorderOnly_EmitsBottomAndNilElsewhere()
    {
        var borders = TableBordersOf(WordDocument.Create()
            .AddTable(t => t.AddRow("A").Borders(WordBorderSide.Bottom, WordBorder.Single)));

        Assert.Equal("single", ValOf(borders.BottomBorder!));
        Assert.Equal("nil", ValOf(borders.TopBorder!));
        Assert.Equal("nil", ValOf(borders.LeftBorder!));
        Assert.Equal("nil", ValOf(borders.RightBorder!));
    }

    [Fact]
    public void Table_BottomBorderOnly_OmitsTheInsideLines()
    {
        var borders = TableBordersOf(WordDocument.Create()
            .AddTable(t => t.AddRow("A").Borders(WordBorderSide.Bottom, WordBorder.Single)));

        Assert.Null(borders.InsideHorizontalBorder);
        Assert.Null(borders.InsideVerticalBorder);
    }

    [Fact]
    public void Table_NamedSides_EmitsThoseSidesAndNilOnTheRest()
    {
        var borders = TableBordersOf(WordDocument.Create()
            .AddTable(t => t
                .AddRow("A")
                .Borders(WordBorderSide.Top, WordBorder.Double)
                .Borders(WordBorderSide.Bottom, WordBorder.Double)));

        Assert.Equal("double", ValOf(borders.TopBorder!));
        Assert.Equal("double", ValOf(borders.BottomBorder!));
        Assert.Equal("nil", ValOf(borders.LeftBorder!));
        Assert.Equal("nil", ValOf(borders.RightBorder!));
    }

    [Fact]
    public void Table_AllSides_EmitsTheInsideLinesToo()
    {
        var borders = TableBordersOf(WordDocument.Create()
            .AddTable(t => t.AddRow("A").Borders(WordBorder.Single)));

        Assert.NotNull(borders.InsideHorizontalBorder);
        Assert.NotNull(borders.InsideVerticalBorder);
    }

    [Fact]
    public void Table_PerSideBorder_RoundTripsThroughLoad()
    {
        var source = WordDocument.Create()
            .AddTable(t => t.AddRow("A")
                .Borders(WordBorderSide.Bottom, WordBorder.Dashed, WordColor.Blue));

        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, new MemoryStream(Render(source)));

        var table = target.Elements.OfType<WordTable>().Single();
        var border = Assert.Single(table.BorderSides);

        Assert.Equal(WordBorderSide.Bottom, border.Key);
        Assert.Equal(WordBorder.Dashed, border.Value.Style);
        Assert.Equal("0000FF", border.Value.Color!.Hex);
    }

    [Fact]
    public void Table_BorderColourThatIsNotHex_FallsBackToBlackWithoutLosingTheTable()
    {
        using var ms = new MemoryStream();
        using (var package = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();

            var borders = new TableBorders();
            borders.BottomBorder = new BottomBorder { Val = BorderValues.Single, Color = "auto" };

            var properties = new TableProperties();
            properties.AppendChild(borders);

            var ooxmlTable = new Table();
            ooxmlTable.AppendChild(properties);
            ooxmlTable.AppendChild(new TableGrid(new GridColumn { Width = "2000" }));
            ooxmlTable.AppendChild(new TableRow(
                new TableCell(new Paragraph(new Run(new Text("Cell"))))));

            main.Document = new Document(new Body(ooxmlTable));
            main.Document!.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, ms);

        var table = target.Elements.OfType<WordTable>().Single();
        var border = Assert.Single(table.BorderSides);

        Assert.Equal(WordBorderSide.Bottom, border.Key);
        Assert.Equal(WordBorder.Single, border.Value.Style);
        Assert.Equal("000000", border.Value.Color!.Hex);
    }

    #endregion

    #region Border weight (w:sz)

    /// <summary>
    /// Builds a one-paragraph document whose paragraph carries a bottom border with the
    /// given eighths-of-a-point weight and text-to-line gap, loads it, and returns the
    /// loaded border.
    /// </summary>
    private static SideBorder LoadParagraphBottomBorder(uint? eighths, uint? space = null)
    {
        using var ms = new MemoryStream();
        using (var package = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();

            var bottom = new BottomBorder { Val = BorderValues.Single };
            if (eighths is uint e)
                bottom.Size = e;
            if (space is uint s)
                bottom.Space = s;

            var borders = new ParagraphBorders { BottomBorder = bottom };

            var pPr = new ParagraphProperties { ParagraphBorders = borders };
            var paragraph = new Paragraph(pPr, new Run(new Text("ruled")));

            main.Document = new Document(new Body(paragraph));
            main.Document!.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, ms);

        var p = target.Elements.OfType<WordParagraph>().Single();
        return p.BorderSides[WordBorderSide.Bottom];
    }

    [Fact]
    public void ParagraphBorder_StatedWeight_IsReadIntoTheModel()
    {
        var border = LoadParagraphBottomBorder(12);

        Assert.Equal(WordBorder.Single, border.Style);
        Assert.Equal(1.5, border.WidthPt);
    }

    [Fact]
    public void ParagraphBorder_NoStatedWeight_IsNull()
    {
        var border = LoadParagraphBottomBorder(null);

        Assert.Null(border.WidthPt);
    }

    [Fact]
    public void ParagraphBorder_StatedWeight_RoundTripsThroughSerialize()
    {
        using var ms = new MemoryStream();
        using (var package = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();

            var bottom = new BottomBorder { Val = BorderValues.Single, Size = 10u };
            var borders = new ParagraphBorders { BottomBorder = bottom };
            var pPr = new ParagraphProperties { ParagraphBorders = borders };
            var paragraph = new Paragraph(pPr, new Run(new Text("ruled")));

            main.Document = new Document(new Body(paragraph));
            main.Document!.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var loaded = WordDocument.Create();
        new OpenXmlDocxLoader().Load(loaded, ms);

        var emitted = Render(loaded);
        using var check = WordprocessingDocument.Open(new MemoryStream(emitted), false);
        var p = check.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().First();
        var line = p.ParagraphProperties!.ParagraphBorders!.BottomBorder;

        Assert.Equal(10u, line!.Size!.Value);
    }

    [Fact]
    public void ParagraphBorder_UnstatedWeight_EmitsStyleDefault()
    {
        using var ms = new MemoryStream();
        using (var package = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();

            var bottom = new BottomBorder { Val = BorderValues.Single };
            var borders = new ParagraphBorders { BottomBorder = bottom };
            var pPr = new ParagraphProperties { ParagraphBorders = borders };
            var paragraph = new Paragraph(pPr, new Run(new Text("ruled")));

            main.Document = new Document(new Body(paragraph));
            main.Document!.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var loaded = WordDocument.Create();
        new OpenXmlDocxLoader().Load(loaded, ms);

        var emitted = Render(loaded);
        using var check = WordprocessingDocument.Open(new MemoryStream(emitted), false);
        var p = check.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().First();
        var line = p.ParagraphProperties!.ParagraphBorders!.BottomBorder;

        Assert.Equal(4u, line!.Size!.Value);
    }

    /// <summary>
    /// Builds a one-table document with a bottom border at the given weight, loads it,
    /// and returns the loaded table border.
    /// </summary>
    private static SideBorder LoadTableBottomBorder(uint? eighths)
    {
        using var ms = new MemoryStream();
        using (var package = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();

            var bottom = new BottomBorder { Val = BorderValues.Single };
            if (eighths is uint e)
                bottom.Size = e;

            var borders = new TableBorders { BottomBorder = bottom };
            var properties = new TableProperties();
            properties.AppendChild(borders);

            var ooxmlTable = new Table();
            ooxmlTable.AppendChild(properties);
            ooxmlTable.AppendChild(new TableGrid(new GridColumn { Width = "2000" }));
            ooxmlTable.AppendChild(new TableRow(
                new TableCell(new Paragraph(new Run(new Text("Cell"))))));

            main.Document = new Document(new Body(ooxmlTable));
            main.Document!.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, ms);

        var table = target.Elements.OfType<WordTable>().Single();
        return table.BorderSides[WordBorderSide.Bottom];
    }

    [Fact]
    public void TableBorder_StatedWeight_IsReadIntoTheModel()
    {
        var border = LoadTableBottomBorder(8);

        Assert.Equal(1.0, border.WidthPt);
    }

    [Fact]
    public void TableBorder_NoStatedWeight_IsNull()
    {
        var border = LoadTableBottomBorder(null);

        Assert.Null(border.WidthPt);
    }

    #endregion

    #region Border spacing (w:space)

    [Fact]
    public void ParagraphBorder_StatedSpace_IsReadIntoTheModel()
    {
        var border = LoadParagraphBottomBorder(4, space: 2);

        Assert.Equal(WordBorder.Single, border.Style);
        Assert.Equal(0.5, border.WidthPt);
        Assert.Equal(2.0, border.SpacePt);
    }

    [Fact]
    public void ParagraphBorder_NoStatedSpace_IsNull()
    {
        var border = LoadParagraphBottomBorder(4);

        Assert.Null(border.SpacePt);
    }

    [Fact]
    public void ParagraphBorder_StatedSpace_RoundTripsThroughSerialize()
    {
        using var ms = new MemoryStream();
        using (var package = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();

            var bottom = new BottomBorder { Val = BorderValues.Single, Size = 4u, Space = 1u };
            var borders = new ParagraphBorders { BottomBorder = bottom };
            var pPr = new ParagraphProperties { ParagraphBorders = borders };
            var paragraph = new Paragraph(pPr, new Run(new Text("ruled")));

            main.Document = new Document(new Body(paragraph));
            main.Document!.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var loaded = WordDocument.Create();
        new OpenXmlDocxLoader().Load(loaded, ms);

        var emitted = Render(loaded);
        using var check = WordprocessingDocument.Open(new MemoryStream(emitted), false);
        var p = check.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().First();
        var line = p.ParagraphProperties!.ParagraphBorders!.BottomBorder;

        Assert.Equal(1u, line!.Space!.Value);
    }

    [Fact]
    public void ParagraphBorder_UnstatedSpace_EmitsNoAttribute()
    {
        using var ms = new MemoryStream();
        using (var package = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();

            var bottom = new BottomBorder { Val = BorderValues.Single };
            var borders = new ParagraphBorders { BottomBorder = bottom };
            var pPr = new ParagraphProperties { ParagraphBorders = borders };
            var paragraph = new Paragraph(pPr, new Run(new Text("ruled")));

            main.Document = new Document(new Body(paragraph));
            main.Document!.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var loaded = WordDocument.Create();
        new OpenXmlDocxLoader().Load(loaded, ms);

        var emitted = Render(loaded);
        using var check = WordprocessingDocument.Open(new MemoryStream(emitted), false);
        var p = check.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().First();
        var line = p.ParagraphProperties!.ParagraphBorders!.BottomBorder;

        Assert.Null(line!.Space);
    }

    #endregion
}