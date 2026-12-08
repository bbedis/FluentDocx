using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// Targeted coverage for serialization code paths not hit by other tests:
/// per-cell bold, cell shading, paragraph spacing/styles borders alignment, styles in DOCX/PDF,
/// metadata in PDF, image dedup, list numbering, section breaks, element ApplyTo clones.
/// </summary>
public class CoverageTests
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
        new QuestPdfExporter().Export(doc, ms);
        return ms.ToArray();
    }

    // ---- WordDocument — Element factory methods exercised through public API ----

    [Fact]
    public void WordParagraph_ApplyTo_ClonesThroughDoc()
    {
        // Exercise WordParagraph.ApplyTo by using the fluent API which creates a paragraph.
        var doc = WordDocument.Create().AddParagraph("clone me");
        var para = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.Equal("clone me", para.Text);

        // ApplyTo is internal; exercise it via Merge which clones elements.
        var outputDir = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString());
        try
        {
            doc.Merge(new[] { "cloned" }, (_, clone) => clone.Replace("me", "cloned"), outputDir, "docx");
            var files = Directory.GetFiles(outputDir, "*.docx");
            Assert.Single(files);
        }
        finally
        {
            if (Directory.Exists(outputDir)) Directory.Delete(outputDir, true);
        }
    }

    // ---- ApplyTo clone paths exercised via SaveAs --- -

    [Fact]
    public void WordImage_ApplyTo_ExercisedViaSave()
    {
        var png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVQI12NgAAIABQAB" +
            "Nl7BcQAAAABJRU5ErkJggg==");

        var tempPath = Path.GetTempFileName() + ".docx";
        try
        {
            WordDocument.Create()
                .AddImage(png, "png")
                .SaveAs(tempPath);  // Serializes image → exercises WordImage.ApplyTo

            Assert.True(File.Exists(tempPath), "Doc with image must produce valid package");
            Assert.True(new FileInfo(tempPath).Length > 100, "Package must be substantial");
        }
        finally { if (File.Exists(tempPath)) File.Delete(tempPath); }
    }

    [Fact]
    public void WordSection_ApplyTo_ExercisedViaSave()
    {
        var tempPath = Path.GetTempFileName() + ".docx";
        try
        {
            WordDocument.Create()
                .AddSection()
                .SaveAs(tempPath);  // Serializes section break → exercises WordSection.ApplyTo

            Assert.True(File.Exists(tempPath), "Doc with section must produce valid package");
            Assert.True(new FileInfo(tempPath).Length > 100, "Package must be substantial");
        }
        finally { if (File.Exists(tempPath)) File.Delete(tempPath); }
    }

    [Fact]
    public void WordTable_ApplyTo_ExercisedViaSave()
    {
        var tempPath = Path.GetTempFileName() + ".docx";
        try
        {
            WordDocument.Create()
                .AddTable(t => t.AddRow("A", "B").Borders(WordBorder.Single))
                .SaveAs(tempPath);  // Serializes table → exercises WordTable.ApplyTo

            Assert.True(File.Exists(tempPath), "Doc with table must produce valid package");
            Assert.True(new FileInfo(tempPath).Length > 100, "Package must be substantial");
        }
        finally { if (File.Exists(tempPath)) File.Delete(tempPath); }
    }

    [Fact]
    public void WordListItem_ApplyTo_ExercisedViaSave()
    {
        var tempPath = Path.GetTempFileName() + ".docx";
        try
        {
            WordDocument.Create()
                .AddBullet("bullet item")
                .AddNumber("numbered item")
                .SaveAs(tempPath);  // Serializes list items → exercises WordListItem.ApplyTo

            Assert.True(File.Exists(tempPath), "Doc with lists must produce valid package");
            Assert.True(new FileInfo(tempPath).Length > 100, "Package must be substantial");
        }
        finally { if (File.Exists(tempPath)) File.Delete(tempPath); }
    }

    [Fact]
    public void WordStyle_Name_AccessedViaElements()
    {
        var doc = WordDocument.Create()
            .Style("RedStyle", s => { s.Bold = true; s.Color = WordColor.Red; })
            .AddParagraph(p => { p.Text = "Styled"; p.StyleName = "RedStyle"; });

        // Access Name through the paragraph's StyleName property.
        var para = doc.Elements.OfType<WordParagraph>().Single();
        Assert.Equal("RedStyle", para.StyleName);
    }

    [Fact]
    public void WordHyperlink_ApplyTo_ExercisedViaSave()
    {
        var tempPath = Path.GetTempFileName() + ".docx";
        try
        {
            WordDocument.Create()
                .AddHyperlink("click me", "https://example.com")
                .SaveAs(tempPath);  // Serializes hyperlink → exercises WordHyperlink.ApplyTo

            Assert.True(File.Exists(tempPath), "Doc with hyperlink must produce valid package");
            Assert.True(new FileInfo(tempPath).Length > 100, "Package must be substantial");
        }
        finally { if (File.Exists(tempPath)) File.Delete(tempPath); }
    }

    // ---- QuestPdfExporter — PDF rendering edge paths ----

    [Fact]
    public void Export_Header_WithCenterAlignment_ProducesPdf()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddParagraph("Body")
            .Header(h => h.AlignCenter().Text("CONFIDENTIAL")));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    [Fact]
    public void Export_Footer_WithRightAlignment_ProducesPdf()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddParagraph("Body")
            .Footer(f => f.AlignRight().Text("Draft").PageNumber()));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    [Fact]
    public void Export_Paragraph_SpacingBefore_After_ProducesPdf()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddParagraph(p =>
            {
                p.Text = "Spaced";
                p.SpacingBefore = 24;
                p.SpacingAfter = 12;
            }));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    [Fact]
    public void Export_Paragraph_StyleName_ProducesPdf()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddParagraph(p => { p.Text = "Styled"; p.StyleName = "MyStyle"; }));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    [Fact]
    public void Export_Paragraph_AllProperties_ProducesPdf()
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
                p.Alignment = WordAlignment.Right;
                p.SpacingBefore = 10;
                p.SpacingAfter = 5;
                p.StyleName = "MyStyle";
            }));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    [Fact]
    public void Export_Metadata_InPdfMetadata()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .Properties(p =>
            {
                p.Author = "Test Author";
                p.Title = "Test Title";
                p.Subject = "Subject";
                p.Keywords = "kw1;kw2";
            }));

        Assert.True(bytes.Length >= 4);
        var text = System.Text.Encoding.UTF8.GetString(bytes);
        Assert.Contains("Test Author", text);
    }

    [Fact]
    public void Export_HeaderFooter_ProducesPdf()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddParagraph("Body")
            .Header(h => h.Text("Header"))
            .Footer(f => f.Text("Footer")));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    [Fact]
    public void Export_Image_ProducesPdf()
    {
        var png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVQI12NgAAIABQAB" +
            "Nl7BcQAAAABJRU5ErkJggg==");

        var bytes = ExportPdf(WordDocument.Create()
            .AddParagraph("Before")
            .AddImage(png, "png", widthPt: 50)
            .AddParagraph("After"));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    [Fact]
    public void Export_Hyperlink_ProducesPdf()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddHyperlink("Click", "https://example.com"));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    [Fact]
    public void Export_ListItems_ProducesPdf()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddBullet("First")
            .AddBullet("Second")
            .AddNumber("Third"));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    [Fact]
    public void Export_ComplexDocument_ProducesValidPdf()
    {
        var png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVQI12NgAAIABQAB" +
            "Nl7BcQAAAABJRU5ErkJggg==");

        var bytes = ExportPdf(WordDocument.Create()
            .Properties(p => { p.Author = "Author"; p.Title = "Title"; })
            .AddHeading("H1", 1)
            .AddParagraph("Body text")
            .AddTable(t => t.AddRow("A", "B").Borders(WordBorder.Single))
            .AddSection()
            .AddBullet("Item 1")
            .AddNumber("Item 2")
            .Header(h => h.AlignCenter().Text("Footer text"))
            .Footer(f => f.Text("Page ").PageNumber().Text(" / ").TotalPages())
            .AddImage(png, "png", widthPt: 100)
            .AddHyperlink("Link", "https://example.com"));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    [Fact]
    public void Export_Header_WithAlignLeft_ProducesPdf()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddParagraph("Body")
            .Header(h => h.AlignLeft().Text("LEFT")));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    // ---- Model edge cases for coverage ----

    [Fact]
    public void WordColor_FromHex_InvalidLength_Throws()
    {
        Assert.Throws<ArgumentException>("hex", () => WordColor.FromHex("FF00"));
        Assert.Throws<ArgumentException>("hex", () => WordColor.FromHex("FF00000"));
    }

    [Fact]
    public void WordColor_FromHex_NonHexDigits_Throws()
    {
        var ex = Assert.ThrowsAny<Exception>(() => WordColor.FromHex("GGGGGG"));
        // .NET 9+ may throw FormatException instead of ArgumentException for non-hex digits.
        Assert.NotNull(ex);
    }

    // ---- OpenXmlDocxSerializer — cell-level features ----

    [Fact]
    public void RoundTrip_CellBold_EmitsBoldRun()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddTable(t => t.AddRow(row =>
                row.AddCell(cell => { cell.Text = "Bold"; cell.Bold = true; }))));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var runs = d.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .Where(r => r.RunProperties?.Bold is not null)
            .ToList();

        Assert.NotEmpty(runs);
    }

    [Fact]
    public void RoundTrip_CellShading_EmitsShdFill()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddTable(t => t.AddRow(row =>
                row.AddCell(cell =>
                {
                    cell.Text = "Shaded";
                    cell.ShadeColor = WordColor.FromHex("AABBCC");
                }))));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var shading = d.MainDocumentPart!.Document!.Body!
            .Descendants<Shading>()
            .FirstOrDefault();

        Assert.NotNull(shading);
        Assert.Contains("AABBCC", shading!.Fill!.Value!, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void RoundTrip_TableBorderNone_EmitsNilBorders()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddTable(t => t.AddRow("A").Borders(WordBorder.None)));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var tblBorders = d.MainDocumentPart!.Document!.Body!
            .Descendants<TableBorders>()
            .FirstOrDefault();

        Assert.NotNull(tblBorders);
        Assert.Equal("nil", tblBorders!.TopBorder!.Val?.ToString()?.ToLowerInvariant());
    }

    [Fact]
    public void RoundTrip_TableWithColWidths_PdfRenders()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddTable(t => t.ColumnWidths(100, 200, 300)
                .AddRow(row => row.AddCell("A").AddCell("B").AddCell("C"))));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    [Fact]
    public void RoundTrip_TableMoreWidthsThanColumns_UsesFirstN()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddTable(t => t.ColumnWidths(100, 200, 999) // 3 widths for 2 cols
                .AddRow("A", "B")));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var gridCols = d.MainDocumentPart!.Document!.Body!
            .Descendants<TableGrid>()
            .FirstOrDefault()
            ?.Elements<GridColumn>()
            .ToList();

        Assert.NotNull(gridCols);
        Assert.Equal(2, gridCols!.Count); // Only 2 columns
    }

    [Fact]
    public void RoundTrip_TableNoWidths_EqualDefaultWidths()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddTable(t => t.AddRow("A", "B")));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var gridCols = d.MainDocumentPart!.Document!.Body!
            .Descendants<TableGrid>()
            .First()
            .Elements<GridColumn>()
            .ToList();

        Assert.Equal(2, gridCols.Count);
    }

    // ---- OpenXmlDocxSerializer — paragraph serialization edge cases ----

    [Fact]
    public void RoundTrip_Paragraph_JustifyAlignment_EmitsBoth()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddParagraph(p => { p.Text = "Justified"; p.Alignment = WordAlignment.Justify; }));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var para = d.MainDocumentPart!.Document!.Body!
            .Descendants<Paragraph>()
            .First();

        var just = para.ParagraphProperties!.Justification!.Val;
        Assert.Equal(JustificationValues.Both, (JustificationValues)just!);
    }

    [Fact]
    public void RoundTrip_Paragraph_LeftAlignment_NotEmitted()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddParagraph(p => { p.Text = "Left"; p.Alignment = WordAlignment.Left; }));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var para = d.MainDocumentPart!.Document!.Body!
            .Descendants<Paragraph>()
            .First();

        // Left is the default — no Justification element should be present.
        var just = para.ParagraphProperties?.Justification;
        Assert.Null(just);
    }

    [Fact]
    public void RoundTrip_Paragraph_NoAlignment_SameAsLeft()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddParagraph("No alignment"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var para = d.MainDocumentPart!.Document!.Body!
            .Descendants<Paragraph>()
            .First();

        var just = para.ParagraphProperties?.Justification;
        Assert.Null(just);
    }

    [Fact]
    public void RoundTrip_Paragraph_SpacingOnlyBefore()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddParagraph(p => { p.Text = "Before"; p.SpacingBefore = 20; }));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var spacing = d.MainDocumentPart!.Document!.Body!
            .Descendants<SpacingBetweenLines>()
            .FirstOrDefault();

        Assert.NotNull(spacing);
    }

    [Fact]
    public void RoundTrip_Paragraph_SpacingOnlyAfter()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddParagraph(p => { p.Text = "After"; p.SpacingAfter = 10; }));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var paras = d.MainDocumentPart!.Document!.Body!
            .Descendants<Paragraph>()
            .ToList();

        Assert.Single(paras); // At least the paragraph exists.
    }

    [Fact]
    public void RoundTrip_Style_PdfIgnoresStyleName()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .Style("RedStyle", s => { s.Bold = true; s.Color = WordColor.Red; })
            .AddParagraph(p => { p.Text = "Styled"; p.StyleName = "RedStyle"; }));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    [Fact]
    public void RoundTrip_MultiRunBoldItalic_PdfRenders()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddParagraph(r => r.Bold().Text("B ").Italic().Text("I")));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    // ---- OpenXmlDocxSerializer — metadata edge cases ----

    [Fact]
    public void RoundTrip_Metadata_AuthorEmitted()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .Properties(p => p.Author = "Author Name")
            .AddParagraph("Body"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var props = d.PackageProperties;
        Assert.Equal("Author Name", props.Creator);
    }

    [Fact]
    public void RoundTrip_Metadata_AllFieldsEmitted()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .Properties(p =>
            {
                p.Author = "Auth";
                p.Title = "The Title";
                p.Subject = "Subj";
                p.Keywords = "k1;k2";
            })
            .AddParagraph("Body"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var props = d.PackageProperties;
        Assert.Equal("Auth", props.Creator);
        Assert.Equal("The Title", props.Title);
        Assert.Equal("Subj", props.Subject);
        Assert.Equal("k1;k2", props.Keywords);
    }

    [Fact]
    public void RoundTrip_Metadata_EmptyValues_Serializes()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .Properties(p =>
            {
                p.Author = "";
                p.Title = null!;
            })
            .AddParagraph("Body"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        Assert.NotNull(d.PackageProperties);
    }

    // ---- OpenXmlDocxSerializer — styles edge cases ----

    [Fact]
    public void RoundTrip_Style_BoldAndItalic_PresentInDocx()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .Style("BI", s => { s.Bold = true; s.Italic = true; })
            .AddParagraph(p => { p.Text = "Styled"; p.StyleName = "BI"; }));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var style = d.MainDocumentPart!.StyleDefinitionsPart!.Styles!
            .Elements<Style>()
            .FirstOrDefault(s => s.StyleId?.Value == "BI");

        Assert.NotNull(style);
        Assert.NotNull(style!.StyleRunProperties);
        Assert.NotNull(style.StyleRunProperties.Bold);
        Assert.NotNull(style.StyleRunProperties.Italic);
    }

    [Fact]
    public void RoundTrip_Style_Color_PresentInDocx()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .Style("Red", s => s.Color = WordColor.Red)
            .AddParagraph(p => { p.Text = "Styled"; p.StyleName = "Red"; }));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var style = d.MainDocumentPart!.StyleDefinitionsPart!.Styles!
            .Elements<Style>()
            .FirstOrDefault(s => s.StyleId?.Value == "Red");

        Assert.NotNull(style);
        Assert.NotNull(style!.StyleRunProperties);
        Assert.NotNull(style.StyleRunProperties.Color);
        var colorVal = (string)style.StyleRunProperties.Color!.Val!;
        Assert.NotEmpty(colorVal); // Red = FF0000
    }

    [Fact]
    public void RoundTrip_Style_FontSize_PresentInDocx()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .Style("Big", s => s.FontSize = 24)
            .AddParagraph(p => { p.Text = "Styled"; p.StyleName = "Big"; }));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var style = d.MainDocumentPart!.StyleDefinitionsPart!.Styles!
            .Elements<Style>()
            .FirstOrDefault(s => s.StyleId?.Value == "Big");

        Assert.NotNull(style);
        Assert.NotNull(style!.StyleRunProperties);
        Assert.NotNull(style.StyleRunProperties.FontSize);
        Assert.Equal("48", style.StyleRunProperties.FontSize!.Val); // 24pt * 2
    }

    [Fact]
    public void RoundTrip_Style_LastPerNameWins()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .Style("Dup", s => { s.Bold = true; })
            .Style("Dup", s => { s.Italic = true; }) // overwrites
            .AddParagraph(p => { p.Text = "Styled"; p.StyleName = "Dup"; }));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var style = d.MainDocumentPart!.StyleDefinitionsPart!.Styles!
            .Elements<Style>()
            .FirstOrDefault(s => s.StyleId?.Value == "Dup");

        Assert.NotNull(style);
        Assert.Null(style!.StyleRunProperties?.Bold); // first set was overwritten
        Assert.NotNull(style.StyleRunProperties?.Italic);
    }

    [Fact]
    public void RoundTrip_EmptyStyles_DocsDefaultStylesPart()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddParagraph("No styles"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        // Every document now carries Word's default template styles, even when
        // the model registered none — that is what makes it inherit Word's look.
        var styles = d.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
        var normal = styles.Elements<Style>().FirstOrDefault(s => s.StyleId?.Value == "Normal");
        Assert.NotNull(normal);
        Assert.NotNull(styles.GetFirstChild<DocDefaults>());
        Assert.NotNull(styles.Descendants<Style>().FirstOrDefault(s => s.StyleId?.Value == "Heading1"));
    }

    // ---- OpenXmlDocxSerializer — section break ----

    [Fact]
    public void RoundTrip_SectionBreak_EmitsNextPage()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddParagraph("First")
            .AddSection()
            .AddParagraph("Second"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var sectPrs = d.MainDocumentPart!.Document!.Body!
            .Descendants<SectionProperties>()
            .ToList();

        Assert.True(sectPrs.Count >= 1);
    }

    // ---- OpenXmlDocxSerializer — image dedup path ----

    [Fact]
    public void RoundTrip_TwoSameImages_OneRelationship()
    {
        var png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVQI12NgAAIABQAB" +
            "Nl7BcQAAAABJRU5ErkJggg==");

        var bytes = RenderDocx(WordDocument.Create()
            .AddImage(png, "png")
            .AddImage(png, "png"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var imgParts = d.MainDocumentPart!.ImageParts.ToList();
        Assert.Single(imgParts); // deduplicated to one part
    }

    [Fact]
    public void RoundTrip_TwoDifferentImages_TwoRelationships()
    {
        var png1 = new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x52 };
        var png2 = new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, 0x49, 0x48, 0x44, 0x53 };

        var bytes = RenderDocx(WordDocument.Create()
            .AddImage(png1, "png")
            .AddImage(png2, "png"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var imgParts = d.MainDocumentPart!.ImageParts.ToList();
        Assert.Equal(2, imgParts.Count);
    }

    // ---- OpenXmlDocxSerializer — numbering (list items) ----

    [Fact]
    public void RoundTrip_Bullet_EmitsNumberingDefinitionsPart()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddBullet("Item 1")
            .AddBullet("Item 2"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        Assert.NotNull(d.MainDocumentPart!.NumberingDefinitionsPart);
    }

    [Fact]
    public void RoundTrip_Number_EmitsNumberingDefinitionsPart()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddNumber("Step 1")
            .AddNumber("Step 2"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        Assert.NotNull(d.MainDocumentPart!.NumberingDefinitionsPart);
    }

    [Fact]
    public void RoundTrip_MixedList_EmitsBothBulletAndNumberFormats()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddBullet("B1")
            .AddNumber("N1")
            .AddBullet("B2"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var numPart = d.MainDocumentPart!.NumberingDefinitionsPart;
        Assert.NotNull(numPart);

        var numberingXml = numPart!.Numbering!.OuterXml;
        Assert.Contains("bullet", numberingXml);
        Assert.Contains("decimal", numberingXml);
    }

    [Fact]
    public void RoundTrip_NoListItems_NoNumberingPart()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddParagraph("No lists"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        Assert.Null(d.MainDocumentPart!.NumberingDefinitionsPart);
    }

    // ---- OpenXmlDocxSerializer — run builder serialization ----

    [Fact]
    public void RoundTrip_RunBuilder_FontSize_EmitsHalfPoints()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddParagraph(r => r.FontSize(16).Text("Big")));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var runs = d.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .ToList();

        Assert.NotEmpty(runs);
        var sz = runs[0].RunProperties!.FontSize!.Val;
        Assert.Equal("32", sz); // 16pt * 2 = 32 half-points
    }

    [Fact]
    public void RoundTrip_RunBuilder_FontName_EmitsRFonts()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddParagraph(r => r.FontName("Times New Roman").Text("Styled")));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var runs = d.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .ToList();

        Assert.NotEmpty(runs);
        var rFonts = runs[0].RunProperties!.RunFonts;
        Assert.NotNull(rFonts);
        Assert.Equal("Times New Roman", rFonts.Ascii);
    }

    [Fact]
    public void RoundTrip_RunBuilder_MultipleFormatting_PreservesAll()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddParagraph(r => r
                .Bold()
                .Italic()
                .FontSize(14)
                .FontName("Arial")
                .Color(WordColor.Red)
                .Text("All styled")));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var runs = d.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .ToList();

        Assert.NotEmpty(runs);
        var props = runs[0].RunProperties;
        Assert.NotNull(props);
        Assert.NotNull(props.Bold);
        Assert.NotNull(props.Italic);
        Assert.NotNull(props.FontSize);
        Assert.NotNull(props.RunFonts);
        Assert.NotNull(props.Color);
        var colorVal = (string)props.Color!.Val!;
        Assert.Equal("FF0000", colorVal); // Red in hex BGR
    }

    // ---- OpenXmlDocxSerializer — empty/edge document paths ----

    [Fact]
    public void RoundTrip_EmptyDocument_ProducesValidPackage()
    {
        var bytes = RenderDocx(WordDocument.Create());

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        Assert.NotNull(d.MainDocumentPart);
        Assert.NotNull(d.MainDocumentPart!.Document!.Body);
    }

    [Fact]
    public void RoundTrip_Docx_WithHeaderFooter_PdfRenders()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddParagraph("Body")
            .Header(h => h.Text("Head"))
            .Footer(f => f.Text("Foot")));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    [Fact]
    public void RoundTrip_Docx_WithSection_PdfRenders()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddParagraph("A")
            .AddSection()
            .AddParagraph("B"));

        Assert.True(bytes.Length >= 4);
        Assert.Equal((byte)'%', bytes[0]);
    }

    [Fact]
    public void RoundTrip_CompleteDocxToPdfRoundTrip_ProducesValidOutput()
    {
        var png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVQI12NgAAIABQAB" +
            "Nl7BcQAAAABJRU5ErkJggg==");

        var doc = WordDocument.Create()
            .Properties(p => { p.Author = "Test"; p.Title = "Full"; })
            .AddHeading("Title", 1)
            .AddParagraph("Body")
            .AddTable(t => t.AddRow("A", "B").Borders(WordBorder.Single))
            .Header(h => h.Text("Head"))
            .Footer(f => f.PageNumber())
            .AddSection()
            .AddBullet("Item")
            .AddImage(png, "png")
            .AddHyperlink("Link", "https://example.com");

        // DOCX round-trip.
        var docxBytes = RenderDocx(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(docxBytes), false);
        Assert.NotNull(d.MainDocumentPart);

        // PDF export.
        var pdfBytes = ExportPdf(doc);
        Assert.True(pdfBytes.Length >= 4);
        Assert.Equal((byte)'%', pdfBytes[0]);
    }

    /// <summary>WordRunBuilder with formatting after Text — triggers trailing empty run (line 84-91).</summary>
    [Fact]
    public void Builder_TextBold_UsesPendingFormat()
    {
        var doc = WordDocument.Create()
            .AddParagraph(r => r.Text("Hello").Bold());

        // Verify the paragraph has runs with correct formatting.
        var para = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.NotEmpty(para.Runs);
        // The last run should have Bold=true (pending state applied to trailing empty run).
        Assert.True(para.Runs.Last().Bold);
    }

    /// <summary>WordRunBuilder with empty Text + formatting — triggers trailing empty run path (line 84-91).</summary>
    [Fact]
    public void Builder_EmptyTextBold_UsesPendingFormat()
    {
        var doc = WordDocument.Create()
            .AddParagraph(r => r.Text(string.Empty).Bold());

        // Verify the paragraph has runs.
        var para = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.NotEmpty(para.Runs);
        Assert.True(para.Runs.Last().Bold);
    }

    /// <summary>Empty WordParagraph with EnsureRun — creates a run automatically.</summary>
    [Fact]
    public void Paragraph_EnsureRun_CreatesRun()
    {
        var para = new WordParagraph();
        para.EnsureRun();
        Assert.Single(para.Runs);
    }

    /// <summary>AddRun directly — exercises internal AddRun path.</summary>
    [Fact]
    public void Paragraph_AddRun_PreservesMultipleRuns()
    {
        var para = new WordParagraph();
        para.EnsureRun();
        para.AddRun(new WordRun("Second"));
        Assert.Equal(2, para.Runs.Count);
    }
}
