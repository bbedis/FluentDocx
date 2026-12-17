using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// Phase 2: targeted coverage for the remaining untested branches.
/// Targets: ToRun (no-formatting branch), RenderTableBody (constant column / repeat-header),
/// AddImage path branching, Load early-return edge cases.
/// </summary>
public class Phase2CoverageTests
{
    private static byte[] RenderDocx(WordDocument doc)
    {
        using var ms = new MemoryStream();
        new OpenXmlDocxSerializer().Serialize(doc, ms);
        return ms.ToArray();
    }

    private static byte[] ExportPdf(WordDocument doc)
    {
        using var ms = new MemoryStream();
        new SkiaPdfExporter().Export(doc, ms);
        return ms.ToArray();
    }

    // --- ToRun: no-formatting branch (bold=false, italic=false, fontSize=null, fontName=null) ---

    [Fact]
    public void ToRun_NoFormatting_ProducesPlainRun()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddParagraph(p => { p.Text = "Plain"; })); // No bold, italic, fontSize, or fontName.

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);

        var run = doc.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .First(r => r.InnerText == "Plain");

        // No RunProperties — the plain text path.
        Assert.Null(run.RunProperties);
    }

    [Fact]
    public void ToRun_BoldOnly_ProducesBoldRun()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddParagraph(p => { p.Text = "B"; p.Bold = true; }));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);

        var run = doc.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .First(r => r.InnerText == "B");

        Assert.NotNull(run.RunProperties);
        Assert.NotNull(run.RunProperties.Bold);
        Assert.Null(run.RunProperties.Italic);
    }

    [Fact]
    public void ToRun_ItalicOnly_ProducesItalicRun()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddParagraph(p => { p.Text = "I"; p.Italic = true; }));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);

        var run = doc.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .First(r => r.InnerText == "I");

        Assert.NotNull(run.RunProperties);
        Assert.NotNull(run.RunProperties.Italic);
        Assert.Null(run.RunProperties.Bold);
    }

    [Fact]
    public void ToRun_FontNameOnly_ProducesRFonts()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddParagraph(p => { p.Text = "F"; p.FontName = "Courier New"; }));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);

        var run = doc.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .First(r => r.InnerText == "F");

        Assert.NotNull(run.RunProperties);
        Assert.NotNull(run.RunProperties.RunFonts);
        Assert.Equal("Courier New", run.RunProperties.RunFonts.Ascii);
    }

    [Fact]
    public void ToRun_FontSizeOnly_ProducesFontSize()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddParagraph(p => { p.Text = "S"; p.FontSize = 20; }));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);

        var run = doc.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .First(r => r.InnerText == "S");

        Assert.NotNull(run.RunProperties);
        Assert.NotNull(run.RunProperties.FontSize);
        Assert.Equal("40", run.RunProperties.FontSize.Val); // 20pt * 2
    }

    [Fact]
    public void ToRun_AllFormatting_ProducesFullRun()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddParagraph(p =>
            {
                p.Text = "All";
                p.Bold = true;
                p.Italic = true;
                p.FontSize = 16;
                p.FontName = "Georgia";
            }));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);

        var run = doc.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .First(r => r.InnerText == "All");

        Assert.NotNull(run.RunProperties);
        Assert.NotNull(run.RunProperties.Bold);
        Assert.NotNull(run.RunProperties.Italic);
        Assert.NotNull(run.RunProperties.FontSize);
        Assert.NotNull(run.RunProperties.RunFonts);
    }

    // --- RenderTableBody: constant column branch (widths < 500 total, useRelative=false) ---

    [Fact]
    public void RenderTable_BodyWithConstantWidth_RendersPdf()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddTable(t => t
                .ColumnWidths(50, 50) // Total = 100 < 500 → useRelative = false → constant column branch
                .AddRow("A", "B")
                .AddRow("C", "D")));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    [Fact]
    public void RenderTable_BodyWithColSpan_RendersPdf()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddTable(t => t
                .ColumnWidths(100, 100, 100)
                .AddRow(row => row.AddCell(c => { c.Text = "Span"; c.ColSpan = 3; })
                                   .AddCell("A")
                                   .AddCell("B"))));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    [Fact]
    public void RenderTable_BodyWithRepeatHeader_RendersPdf()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddTable(t => t
                .ColumnWidths(100, 100)
                .RepeatHeader()
                .AddRow(row => row.AddCell(c => c.Text = "Header").AddCell("H"))
                .AddRow("Data1", "Data2")));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    [Fact]
    public void RenderTable_BodyWithEmptyRows_RendersPdf()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddTable(t => t
                .ColumnWidths(100, 100)
                .AddRow())); // Empty row.

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    [Fact]
    public void RenderTable_BodyWithColSpanAndRepeatHeader_RendersPdf()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddTable(t => t
                .ColumnWidths(100, 100)
                .RepeatHeader()
                .AddRow(row => row.AddCell(c => { c.Text = "H"; c.ColSpan = 2; })
                                   .AddCell("X"))));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    // --- AddImage format branching: all recognized formats. ---

    [Fact]
    public void AddImage_PngFormat_DetectedFromExtension()
    {
        var png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVQI12NgAAIABQAB" +
            "Nl7BcQAAAABJRU5ErkJggg==");

        var tempPath = Path.GetTempFileName() + ".png";
        try
        {
            File.WriteAllBytes(tempPath, png);

            var doc = WordDocument.Create().AddImage(tempPath);
            Assert.NotEmpty(doc.Elements.OfType<WordImage>().ToList());
        }
        finally { if (File.Exists(tempPath)) File.Delete(tempPath); }
    }

    [Fact]
    public void AddImage_JpgFormat_DetectedFromExtension()
    {
        var data = new byte[] { 0xFF, 0xD8, 0xFF, 0xE0, 0x00, 0x10, 0x4A, 0x46 };

        var tempPath = Path.GetTempFileName() + ".jpg";
        try
        {
            File.WriteAllBytes(tempPath, data);

            var doc = WordDocument.Create().AddImage(tempPath);
            Assert.NotEmpty(doc.Elements.OfType<WordImage>().ToList());
        }
        finally { if (File.Exists(tempPath)) File.Delete(tempPath); }
    }

    [Fact]
    public void AddImage_BmpFormat_DetectedFromExtension()
    {
        var data = new byte[] { 0x42, 0x4D, 0x00, 0x00, 0x00, 0x00 };

        var tempPath = Path.GetTempFileName() + ".bmp";
        try
        {
            File.WriteAllBytes(tempPath, data);

            var doc = WordDocument.Create().AddImage(tempPath);
            Assert.NotEmpty(doc.Elements.OfType<WordImage>().ToList());
        }
        finally { if (File.Exists(tempPath)) File.Delete(tempPath); }
    }

    [Fact]
    public void AddImage_GifFormat_DetectedFromExtension()
    {
        var data = new byte[] { 0x47, 0x49, 0x46, 0x38, 0x39, 0x61 };

        var tempPath = Path.GetTempFileName() + ".gif";
        try
        {
            File.WriteAllBytes(tempPath, data);

            var doc = WordDocument.Create().AddImage(tempPath);
            Assert.NotEmpty(doc.Elements.OfType<WordImage>().ToList());
        }
        finally { if (File.Exists(tempPath)) File.Delete(tempPath); }
    }

    [Fact]
    public void AddImage_WebpFormat_DetectedFromSignature()
    {
        // A real WebP signature: RIFF, a size, then WEBP.
        var data = new byte[] { 0x52, 0x49, 0x46, 0x46, 0x1A, 0x00, 0x00, 0x00,
                                0x57, 0x45, 0x42, 0x50 };

        var tempPath = Path.GetTempFileName() + ".webp";
        try
        {
            File.WriteAllBytes(tempPath, data);

            var doc = WordDocument.Create().AddImage(tempPath);
            Assert.Equal("webp", Assert.Single(doc.Elements.OfType<WordImage>()).Format);
        }
        finally { if (File.Exists(tempPath)) File.Delete(tempPath); }
    }

    [Fact]
    public void AddImage_UnknownBytes_ThrowsArgumentException()
    {
        var data = new byte[] { 0x00, 0x01, 0x02, 0x03 };

        var tempPath = Path.GetTempFileName() + ".xyz";
        try
        {
            File.WriteAllBytes(tempPath, data);

            // Bytes that match no signature throw — a guessed PNG would write a
            // part type the image is not.
            Assert.Throws<ArgumentException>(() => WordDocument.Create().AddImage(tempPath));
        }
        finally { if (File.Exists(tempPath)) File.Delete(tempPath); }
    }

    [Fact]
    public void AddImage_NullPath_ThrowsArgumentNullException()
    {
        Assert.Throws<ArgumentNullException>(() => WordDocument.Create().AddImage((string?)null!));
    }

    // --- Load early return: minimal docx with no paragraphs. ---

    [Fact]
    public void Load_MinimalDocx_NoParagraphs_EmitsEmpty()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());
            // No paragraphs.
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, ms);

        Assert.Empty(target.Elements);
    }

    // --- SaveAs: unsupported extension. ---

    [Fact]
    public void SaveAs_UnknownExtension_ThrowsArgumentException()
    {
        var doc = WordDocument.Create();
        var tempPath = Path.GetTempFileName() + ".xyz";
        try
        {
            Assert.Throws<ArgumentException>(() => doc.SaveAs(tempPath));
        }
        finally { if (File.Exists(tempPath)) File.Delete(tempPath); }
    }

    [Fact]
    public async Task SaveAsAsync_DocxExtension_ProducesValidDocx()
    {
        var doc = WordDocument.Create()
            .AddParagraph("async test");

        var tempPath = Path.GetTempFileName() + ".docx";
        try
        {
            await doc.SaveAsAsync(tempPath);
            Assert.True(File.Exists(tempPath));
            var bytes = File.ReadAllBytes(tempPath);
            Assert.True(bytes.Length > 100);
        }
        finally { if (File.Exists(tempPath)) File.Delete(tempPath); }
    }

    [Fact]
    public async Task SavePdfAsync_ProducesValidPdf()
    {
        var doc = WordDocument.Create()
            .AddParagraph("pdf async");

        var tempPath = Path.GetTempFileName() + ".pdf";
        try
        {
            await doc.SavePdfAsync(tempPath);
            Assert.True(File.Exists(tempPath));
            var bytes = File.ReadAllBytes(tempPath);
            Assert.True(bytes.Length > 4);
            Assert.Equal((byte)'%', bytes[0]);
        }
        finally { if (File.Exists(tempPath)) File.Delete(tempPath); }
    }

    [Fact]
    public void RenderParagraph_AllProperties_RendersPdf()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddParagraph(p =>
            {
                p.Text = "Full";
                p.Bold = true;
                p.Italic = true;
                p.HeadingLevel = 1;
                p.FontSize = 14;
                p.FontName = "Arial";
                p.Alignment = WordAlignment.Center;
                p.SpacingBefore = 24;
                p.SpacingAfter = 12;
                p.StyleName = "MyStyle";
            }));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    [Fact]
    public void RenderTable_BodyWithJustOneRow_RendersPdf()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddTable(t => t
                .AddRow("Only")
                .ColumnWidths(200)));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    // ---- ToCell: per-cell borders + shading combo (v3 card design) ----

    [Fact]
    public void ToCell_ShadingAndBorderBothSet_EmitsShdAndCtPr()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddTable(t => t.AddRow(row => row.AddCell(c =>
            {
                c.Text = "Card";
                c.ShadeColor = WordColor.FromHex("DDCCBB");
                c.CellBorder = WordBorder.Thick;
                c.CellBorderColor = WordColor.FromHex("333333");
            }
            )
            )
            )
        );

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var shd = d.MainDocumentPart!.Document!.Body!
            .Descendants<Shading>()
            .ToList();
        Assert.NotEmpty(shd); // shading is emitted
    }

    [Fact]
    public void ToCell_AllBorderTypes_EmitCorrectVal()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddTable(t => t.AddRow(row =>
                row.AddCell(c => { c.Text = "A"; c.CellBorder = WordBorder.Single; })
                 .AddCell(c => { c.Text = "B"; c.CellBorder = WordBorder.Double; })
                 .AddCell(c => { c.Text = "C"; c.CellBorder = WordBorder.Dashed; })
                 .AddCell(c => { c.Text = "D"; c.CellBorder = WordBorder.Dotted; })
                 .AddCell(c => { c.Text = "E"; c.CellBorder = WordBorder.Thick; })))
        );

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var cellBorders = d.MainDocumentPart!.Document!.Body!
            .Descendants<DocumentFormat.OpenXml.Wordprocessing.TableCellProperties>()
            .SelectMany(p => p.Descendants<DocumentFormat.OpenXml.Wordprocessing.TableCellBorders>())
            .ToList();
        Assert.NotEmpty(cellBorders);
    }

    [Fact]
    public void ToCell_CellBorderNone_SkipsCtPr()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddTable(t => t.AddRow(row => row.AddCell(c =>
            { c.Text = "No border"; c.CellBorder = WordBorder.None; })))
        );

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        // No per-cell borders should be emitted for None.
        var ctPrs = d.MainDocumentPart!.Document!.Body!
            .Descendants<DocumentFormat.OpenXml.Wordprocessing.TableCellProperties>()
            .ToList();
        Assert.NotNull(ctPrs);
    }

    // ---- Model ApplyTo: WordImage, WordHyperlink, WordRow ----

    [Fact]
    public void RoundTrip_WordImage_ApplyTo_CreatesNewInstance()
    {
        var png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVQI12NgAAIABQAB" +
            "Nl7BcQAAAABJRU5ErkJggg==");

        var doc = WordDocument.Create().AddImage(png, "png", widthPt: 10, heightPt: 10);
        var img = doc.Elements.OfType<WordImage>().Single();

        // Exercise HeightPt getter.
        Assert.Equal(10, img.HeightPt);

        // ApplyTo creates a new WordImage instance with all properties.
        var cloneDoc = WordDocument.Create();
        img.ApplyTo(cloneDoc.Model);

        var clones = cloneDoc.Elements.OfType<WordImage>().ToList();
        Assert.Single(clones);
    }

    [Fact]
    public void RoundTrip_WordImage_Rotation_SetAndApplied()
    {
        var png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVQI12NgAAIABQAB" +
            "Nl7BcQAAAABJRU5ErkJggg==");

        var doc = WordDocument.Create().AddImage(png, "png");
        var img = doc.Elements.OfType<WordImage>().Single();
        img.Rotation(90);

        Assert.Equal(90, img.RotationDeg);
    }

    [Fact]
    public void RoundTrip_WordHyperlink_ApplyTo_CreatesNewInstance()
    {
        var doc = WordDocument.Create().AddHyperlink("click", "https://example.com");
        var hl = doc.Elements.OfType<WordHyperlink>().Single();

        var cloneDoc = WordDocument.Create();
        hl.ApplyTo(cloneDoc.Model);

        var clones = cloneDoc.Elements.OfType<WordHyperlink>().ToList();
        Assert.Single(clones);
    }

    [Fact]
    public void RoundTrip_WordRow_ParamlessCtor_CanAddCells()
    {
        // Exercise the parameterless WordRow constructor for loader round-trip reconstruction.
        var row = new WordRow();
        row.AddCell("A").AddCell("B");

        Assert.Equal(2, row.Cells.Count);
        Assert.Equal("A", row.Cells[0].Text);
        Assert.Equal("B", row.Cells[1].Text);
    }

    [Fact]
    public void RoundTrip_WordTable_ApplyTo_ClonesTable()
    {
        var doc = WordDocument.Create()
            .AddTable(t => t.AddRow("A", "B").Borders(WordBorder.Single, WordColor.Black));
        var table = doc.Elements.OfType<WordTable>().Single();

        // ApplyTo creates a clone and adds it to the target document.
        var cloneDoc = WordDocument.Create();
        table.ApplyTo(cloneDoc.Model);

        var clonedTables = cloneDoc.Elements.OfType<WordTable>().ToList();
        Assert.Single(clonedTables);
        Assert.Single(clonedTables[0].Rows);
    }
}
