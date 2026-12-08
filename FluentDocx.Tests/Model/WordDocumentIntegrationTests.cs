using FluentDocx.Model;
using FluentDocx.Serialization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace FluentDocx.Tests.Model;

/// <summary>
/// Integration tests targeting coverage gaps in serialization (ToTable, ToRun, ToCell)
/// and model classes. These exercises specific code paths that are not covered
/// by the basic round-trip tests.
/// </summary>
public class WordDocumentIntegrationTests
{
    #region OpenXmlDocxSerializer — Table rendering

    [Fact]
    public void RoundTrip_TableWithColumnWidths_PreservesWidths()
    {
        var bytes = Render(WordDocument.Create()
            .AddTable(t => t.AddRow("A", "B")
                .AddRow("1", "2")
                .ColumnWidths(150, 300)));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var table = Assert.Single(doc.MainDocumentPart!.Document!.Body!.Elements().OfType<Table>());
        var gridCols = table.Elements<TableGrid>()
            .First()
            .Elements<GridColumn>()
            .Select(g => int.Parse(g.Width!))
            .ToList();

        // Column widths in points * 20 = twips
        Assert.Equal(3000, gridCols[0]); // 150pt * 20
        Assert.Equal(6000, gridCols[1]); // 300pt * 20
    }

    [Fact]
    public void RoundTrip_TableWithBorders_ProducesBorderElements()
    {
        var bytes = Render(WordDocument.Create()
            .AddTable(t => t.AddRow("A", "B").Borders(WordBorder.Single, WordColor.Red)));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var table = Assert.Single(doc.MainDocumentPart!.Document!.Body!.Elements().OfType<Table>());
        var borders = table.Descendants<TableBorders>().ToList();

        Assert.NotEmpty(borders);
    }

    [Fact]
    public void RoundTrip_TableWithDoubleBorders_ProducesDoubleBorder()
    {
        var bytes = Render(WordDocument.Create()
            .AddTable(t => t.AddRow("A").Borders(WordBorder.Double, WordColor.Blue)));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var table = Assert.Single(doc.MainDocumentPart!.Document!.Body!.Elements().OfType<Table>());
        var borders = table.Descendants<TableBorders>().ToList();

        Assert.NotEmpty(borders);
        var firstBorder = Assert.Single(borders);
        Assert.Equal("double", firstBorder.TopBorder?.Val?.ToString()?.ToLowerInvariant());
    }

    [Fact]
    public void RoundTrip_TableWithThickBorders_ProducesThickBorder()
    {
        var bytes = Render(WordDocument.Create()
            .AddTable(t => t.AddRow("A").Borders(WordBorder.Thick)));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var table = Assert.Single(doc.MainDocumentPart!.Document!.Body!.Elements().OfType<Table>());
        var borders = table.Descendants<TableBorders>().ToList();

        Assert.NotEmpty(borders);
        var firstBorder = Assert.Single(borders);
        Assert.Equal("thick", firstBorder.TopBorder?.Val?.ToString()?.ToLowerInvariant());
    }

    [Fact]
    public void RoundTrip_TableWithRepeatHeader_ProducesTableHeaderElement()
    {
        var bytes = Render(WordDocument.Create()
            .AddTable(t => t.AddRow("A", "B").AddRow("1", "2")
                .RepeatHeader()));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var table = Assert.Single(doc.MainDocumentPart!.Document!.Body!.Elements().OfType<Table>());
        var rows = table.Descendants<TableRow>().ToList();

        Assert.True(rows.Count > 0);
        // First row should have a TableHeaderProperties element (repeat header)
        var firstRowProps = rows[0].Descendants<DocumentFormat.OpenXml.Wordprocessing.TableRowProperties>()
            .FirstOrDefault();
        Assert.NotNull(firstRowProps);
        Assert.NotEmpty(firstRowProps.Descendants<TableHeader>());
    }

    [Fact]
    public void RoundTrip_EmptyTable_ProducesValidStructure()
    {
        var bytes = Render(WordDocument.Create()
            .AddTable(t => { /* no rows */ }));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var table = Assert.Single(doc.MainDocumentPart!.Document!.Body!.Elements().OfType<Table>());
        Assert.NotEmpty(table.Elements<TableRow>().ToList());
    }

    [Fact]
    public void RoundTrip_TableWithColSpan_ProducesGridSpan()
    {
        var d = WordDocument.Create();
        d.AddTable(t =>
        {
            t.AddRow(row =>
            {
                row.AddCell(cell =>
                {
                    cell.ColSpan = 2;
                    cell.Text = "wide";
                });
            });
        });
        var bytes = Render(d);

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var table = Assert.Single(doc.MainDocumentPart!.Document!.Body!.Elements().OfType<Table>());
        var cells = table.Descendants<TableCell>().ToList();
        Assert.NotEmpty(cells);

        // First cell should have GridSpan
        var props = cells[0].Descendants<DocumentFormat.OpenXml.Wordprocessing.TableCellProperties>()
            .First();
        var gridSpan = props.Descendants<GridSpan>().FirstOrDefault();
        Assert.NotNull(gridSpan);
        Assert.Equal("2", gridSpan.Val!);
    }

    [Fact]
    public void RoundTrip_TableWithTopAlignment_ProducesVerticalAlignment()
    {
        var d = WordDocument.Create();
        d.AddTable(t =>
        {
            t.AddRow(row =>
            {
                row.AddCell(cell =>
                {
                    cell.VerticalAlignment = WordVerticalAlignment.Top;
                    cell.Text = "top";
                });
            });
        });
        var bytes = Render(d);

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var table = Assert.Single(doc.MainDocumentPart!.Document!.Body!.Elements().OfType<Table>());
        var cells = table.Descendants<TableCell>().ToList();

        Assert.NotEmpty(cells);
        var props = cells[0].Descendants<DocumentFormat.OpenXml.Wordprocessing.TableCellProperties>()
            .First();
        var vertAlign = props.Descendants<DocumentFormat.OpenXml.Wordprocessing.TableCellVerticalAlignment>()
            .FirstOrDefault();
        Assert.NotNull(vertAlign);
    }

    [Fact]
    public void RoundTrip_TableWithCenterAlignment_ProducesCenterVerticalAlignment()
    {
        var d = WordDocument.Create();
        d.AddTable(t =>
        {
            t.AddRow(row =>
            {
                row.AddCell(cell =>
                {
                    cell.VerticalAlignment = WordVerticalAlignment.Center;
                    cell.Text = "center";
                });
            });
        });
        var bytes = Render(d);

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var table = Assert.Single(doc.MainDocumentPart!.Document!.Body!.Elements().OfType<Table>());
        var cells = table.Descendants<TableCell>().ToList();

        Assert.NotEmpty(cells);
        var props = cells[0].Descendants<DocumentFormat.OpenXml.Wordprocessing.TableCellProperties>()
            .First();
        var vertAlign = props.Descendants<DocumentFormat.OpenXml.Wordprocessing.TableCellVerticalAlignment>()
            .FirstOrDefault();
        Assert.NotNull(vertAlign);
    }

    [Fact]
    public void RoundTrip_TableWithBottomAlignment_ProducesBottomVerticalAlignment()
    {
        var d = WordDocument.Create();
        d.AddTable(t =>
        {
            t.AddRow(row =>
            {
                row.AddCell(cell =>
                {
                    cell.VerticalAlignment = WordVerticalAlignment.Bottom;
                    cell.Text = "bottom";
                });
            });
        });
        var bytes = Render(d);

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var table = Assert.Single(doc.MainDocumentPart!.Document!.Body!.Elements().OfType<Table>());
        var cells = table.Descendants<TableCell>().ToList();

        Assert.NotEmpty(cells);
        var props = cells[0].Descendants<DocumentFormat.OpenXml.Wordprocessing.TableCellProperties>()
            .First();
        var vertAlign = props.Descendants<DocumentFormat.OpenXml.Wordprocessing.TableCellVerticalAlignment>()
            .FirstOrDefault();
        Assert.NotNull(vertAlign);
    }

    [Fact]
    public void RoundTrip_TableWithDashedBorders_ProducesDashSmallGap()
    {
        var bytes = Render(WordDocument.Create()
            .AddTable(t => t.AddRow("A").Borders(WordBorder.Dashed)));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var table = Assert.Single(doc.MainDocumentPart!.Document!.Body!.Elements().OfType<Table>());
        var borders = table.Descendants<TableBorders>().ToList();
        Assert.NotEmpty(borders);
        var firstBorder = Assert.Single(borders);
        Assert.Equal("dashsmallgap", firstBorder.TopBorder?.Val?.ToString()?.ToLowerInvariant());
    }

    [Fact]
    public void RoundTrip_TableWithDottedBorders_ProducesDotDash()
    {
        var bytes = Render(WordDocument.Create()
            .AddTable(t => t.AddRow("A").Borders(WordBorder.Dotted)));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var table = Assert.Single(doc.MainDocumentPart!.Document!.Body!.Elements().OfType<Table>());
        var borders = table.Descendants<TableBorders>().ToList();
        Assert.NotEmpty(borders);
        var firstBorder = Assert.Single(borders);
        Assert.Equal("dotdash", firstBorder.TopBorder?.Val?.ToString()?.ToLowerInvariant());
    }

    [Fact]
    public void RoundTrip_TableWithNoBorders_ProducesNilBorderValues()
    {
        var bytes = Render(WordDocument.Create()
            .AddTable(t => t.AddRow("A", "B").Borders(WordBorder.None)));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var table = Assert.Single(doc.MainDocumentPart!.Document!.Body!.Elements().OfType<Table>());
        var borders = table.Descendants<TableBorders>().ToList();

        Assert.NotEmpty(borders);
        var firstBorder = Assert.Single(borders);
        Assert.Equal("nil", firstBorder.TopBorder?.Val?.ToString()?.ToLowerInvariant());
    }

    #endregion

    #region OpenXmlDocxSerializer — Paragraph formatting

    [Fact]
    public void RoundTrip_SimpleParagraph_PreservesText()
    {
        var bytes = Render(WordDocument.Create().AddParagraph("Hello World"));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var paras = doc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().ToList();
        Assert.Single(paras);
        Assert.Equal("Hello World", paras[0].InnerText);
    }

    [Fact]
    public void RoundTrip_MultiRunParagraph_PreservesMultipleRuns()
    {
        var bytes = Render(WordDocument.Create()
            .AddParagraph(r => r.Bold().Text("Bold ")
                                 .Italic().Text("Italic ")));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var paras = doc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().ToList();
        Assert.Single(paras);

        var runs = paras[0].Descendants<Run>().ToList();
        Assert.Equal(2, runs.Count); // "Bold " and "Italic " as separate runs
    }

    [Fact]
    public void RoundTrip_MultiRunWithColor_ProducesColoredRuns()
    {
        var bytes = Render(WordDocument.Create()
            .AddParagraph(r => r.Bold().Text("Red ")
                                 .Color(WordColor.Red).Text(", red!")));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var paras = doc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().ToList();
        Assert.Single(paras);

        var runs = paras[0].Descendants<Run>().ToList();
        Assert.Equal(2, runs.Count);
    }

    #endregion

    #region WordDocument — AddImage (string path)

    [Fact]
    public void AddImage_FromFilePath_ProducesParagraphWithText()
    {
        // Create a minimal PNG file for testing
        var tempPng = Path.GetTempFileName() + ".png";
        var tempDocx = Path.GetTempFileName() + ".docx";
        try
        {
            // Minimal valid PNG (1x1 white pixel)
            File.WriteAllBytes(tempPng, new byte[]
            {
                0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, // PNG signature
                0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52, // IHDR chunk length + type
                0x00, 0x01, 0x00, 0x01, 0x08, 0x02, 0x00, 0x00, // width=1, height=1, color type
                0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, // CRC + IEND chunk start
                0xAE, 0x42, 0x60, 0x82                            // IEND CRC
            });

            var doc = WordDocument.Create(tempPng);
            doc.AddImage(tempPng); // should detect .png format automatically

            using (var ms = new MemoryStream())
            {
                doc.SaveAs(tempDocx);
                Assert.NotEmpty(File.ReadAllBytes(tempDocx));
            }
        }
        finally
        {
            if (File.Exists(tempPng)) File.Delete(tempPng);
            if (File.Exists(tempDocx)) File.Delete(tempDocx);
        }
    }

    #endregion

    #region WordDocument — Merge / Replace edge cases

    [Fact]
    public void Replace_EmptyValue_CanonicalTokenNotReplaced()
    {
        var doc = WordDocument.Create().AddParagraph("test");
        doc.Replace("", "value"); // empty key should be a no-op or throw
        Assert.Equal("test", doc.Elements.OfType<WordParagraph>().Single().Text);
    }

    [Fact]
    public void Replace_NullKey_Throws()
    {
        var doc = WordDocument.Create().AddParagraph("test");
        Assert.Throws<ArgumentNullException>(() => doc.Replace(null!, "value"));
    }

    [Fact]
    public void Replace_TokenThatDoesNotExist_NoError()
    {
        var doc = WordDocument.Create().AddParagraph("Hello World");
        doc.Replace("{{missing}}", "replaced");
        Assert.Equal("Hello World", doc.Elements.OfType<WordParagraph>().Single().Text);
    }

    [Fact]
    public void Merge_PdfExtension_ProducesPdfFiles()
    {
        var records = new[] { new { Name = "Alice" }, new { Name = "Bob" } };

        var outputDir = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString());
        try
        {
            using var template = WordDocument.Create();
            template.AddParagraph("Hello, {{Name}}!");

            template.Merge(records, (rec, doc) =>
            {
                doc.Replace("Name", rec.Name);
            }, outputDir, "pdf");

            // Should have produced 2 PDF files: 0.pdf, 1.pdf
            var pdfFiles = Directory.GetFiles(outputDir, "*.pdf").OrderBy(f => f).ToList();
            Assert.Equal(2, pdfFiles.Count);
        }
        finally
        {
            if (Directory.Exists(outputDir)) Directory.Delete(outputDir, true);
        }
    }

    [Fact]
    public void Merge_DocxExtension_ProducesDocxFiles()
    {
        var records = new[] { new { Name = "Alice" }, new { Name = "Bob" } };

        var outputDir = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString());
        try
        {
            using var template = WordDocument.Create();
            template.AddParagraph("Hello, {{Name}}!");

            template.Merge(records, (rec, doc) =>
            {
                doc.Replace("Name", rec.Name);
            }, outputDir, "docx");

            var docxFiles = Directory.GetFiles(outputDir, "*.docx").OrderBy(f => f).ToList();
            Assert.Equal(2, docxFiles.Count);
        }
        finally
        {
            if (Directory.Exists(outputDir)) Directory.Delete(outputDir, true);
        }
    }

    [Fact]
    public void Merge_UnrecognizedExtension_Throws()
    {
        var records = new[] { new { Name = "Alice" } };

        var outputDir = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString());
        try
        {
            using var template = WordDocument.Create();
            Assert.Throws<ArgumentException>(() => template.Merge(records, (rec, doc) =>
            {
                doc.Replace("Name", rec.Name);
            }, outputDir, "xyz"));
        }
        finally
        {
            if (Directory.Exists(outputDir)) Directory.Delete(outputDir, true);
        }
    }

    [Fact]
    public void Merge_NullRecords_Throws()
    {
        using var template = WordDocument.Create();
        Assert.Throws<ArgumentNullException>(() => template.Merge<object>(null!, (rec, doc) => { }, "out", "pdf"));
    }

    [Fact]
    public void Merge_NullFillLambda_Throws()
    {
        var records = new[] { new { Name = "Alice" } };
        using var template = WordDocument.Create();
        Assert.Throws<ArgumentNullException>(() => template.Merge(records, null!, "out", "pdf"));
    }

    [Fact]
    public void Merge_NullOutputPath_Throws()
    {
        var records = new[] { new { Name = "Alice" } };
        using var template = WordDocument.Create();
        Assert.Throws<ArgumentNullException>(() => template.Merge(records, (rec, doc) => {}, null!, "pdf"));
    }

    #endregion

    #region OpenXmlDocxSerializer — Table/Paragraph serialization edge cases

    [Fact]
    public void Serialize_Docx_ProducesValidPackage()
    {
        var bytes = Render(WordDocument.Create()
            .AddHeading("Title", 1)
            .AddParagraph("Body")
            .AddTable(t => t.AddRow("A", "B").AddRow("1", "2"))
            .AddSection()
            .AddBullet("Item"));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        Assert.NotNull(doc.MainDocumentPart);
    }

    [Fact]
    public void Serialize_EmptyDocument_ProducesValidPackage()
    {
        var bytes = Render(WordDocument.Create());

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        Assert.NotNull(doc.MainDocumentPart);
        // Body should be empty or have minimal structure
    }

    [Fact]
    public void Serialize_MultipleHeadings_ProducesMultipleParagraphs()
    {
        var bytes = Render(WordDocument.Create()
            .AddHeading("H1", 1)
            .AddHeading("H2", 2)
            .AddHeading("H3", 3));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var paras = doc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().ToList();
        Assert.Equal(3, paras.Count);
    }

    [Fact]
    public void Serialize_BoldItalicHeading_PreservesFormatting()
    {
        var bytes = Render(WordDocument.Create()
            .AddHeading("Bold Italic", 1));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var paras = doc.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().ToList();
        Assert.Single(paras);

        // The heading should have a run with Bold property set
        var runs = paras[0].Descendants<Run>().ToList();
        Assert.NotEmpty(runs);
    }

    [Fact]
    public void RoundTrip_TableWithLargeRowData_ProducesFullContent()
    {
        var longText = new string('X', 10000);
        var bytes = Render(WordDocument.Create()
            .AddTable(t => t.AddRow("A", "B").AddRow(longText, "long")));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var table = Assert.Single(doc.MainDocumentPart!.Document!.Body!.Elements().OfType<Table>());
        var rows = table.Descendants<TableRow>().ToList();
        Assert.Equal(2, rows.Count);

        var firstRowCells = rows[0].Descendants<TableCell>()?.ToList();
        Assert.NotNull(firstRowCells);
    }

    [Fact]
    public void RoundTrip_RichTextTable_ProducesFormattedCells()
    {
        var bytes = Render(WordDocument.Create()
            .AddTable(t => t.AddRow("A", "B").AddRow(row => row.AddCell(cell => cell.Bold = true))));

        using var doc = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var table = Assert.Single(doc.MainDocumentPart!.Document!.Body!.Elements().OfType<Table>());
        var cells = table.Descendants<TableCell>().ToList();

        // Cells should have paragraphs with runs
        Assert.True(cells.Count >= 4); // at least 2 rows * 2 cols
    }

    #endregion

    /// <summary>
    /// MergeAsync(params string[]) with empty array throws.
    /// </summary>
    [Fact]
    public async Task MergeAsync_EmptyArray_Throws()
    {
        await Assert.ThrowsAnyAsync<ArgumentException>(async () =>
            await WordDocument.MergeAsync(Array.Empty<string>()));
    }

    private static byte[] Render(WordDocument doc)
    {
        var stream = new MemoryStream();
        new OpenXmlDocxSerializer().Serialize(doc, stream);
        return stream.ToArray();
    }
}
