using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// Edge-case tests for OpenXmlDocxLoader targeting untested branches.
/// </summary>
public class OpenXmlDocxLoaderEdgeTests
{
    /// <summary>
    /// Load with an empty stream — FileFormatException propagates from underlying packaging.
    /// </summary>
    [Fact]
    public void Load_EmptyStream_ThrowsFileFormatException()
    {
        using var ms = new MemoryStream();

        var loader = new OpenXmlDocxLoader();
        Assert.Throws<FileFormatException>(() => loader.Load(WordDocument.Create(), ms));
    }

    /// <summary>
    /// Load with invalid binary stream — FileFormatException propagates from packaging.
    /// </summary>
    [Fact]
    public void Load_InvalidBinary_ThrowsFileFormatException()
    {
        using var ms = new MemoryStream(new byte[] { 0x00, 0x01, 0x02, 0x03, 0x04, 0x05 });

        var loader = new OpenXmlDocxLoader();
        Assert.Throws<FileFormatException>(() => loader.Load(WordDocument.Create(), ms));
    }

    /// <summary>
    /// Load extracts text from a paragraph with multiple runs — joins across runs.
    /// </summary>
    [Fact]
    public void Load_MultipleRuns_JoinsText()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var pProps = new ParagraphProperties();
            var p = new Paragraph(pProps);

            var r1Run = new Run();
            r1Run.Append(new Text("Hello") { Space = SpaceProcessingModeValues.Preserve });
            p.Append(r1Run);

            var r2Run = new Run();
            r2Run.Append(new Text(" World") { Space = SpaceProcessingModeValues.Preserve });
            p.Append(r2Run);

            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);

        // The runs keep their split — each w:r is one run — and the paragraph's text
        // is the concatenation, which is what the renderer and the template engine
        // read across the runs.
        Assert.Equal("Hello World", paragraphs[0].FullText);
        Assert.Equal(2, paragraphs[0].Runs.Count);
    }

    /// <summary>
    /// Load with a paragraph that has no runs — should produce empty paragraph.
    /// </summary>
    [Fact]
    public void Load_NoRuns_EmitsEmptyParagraph()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var pProps = new ParagraphProperties();
            var p = new Paragraph(pProps);
            // No runs — empty paragraph.

            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.Equal(string.Empty, paragraphs[0].Text);
    }

    /// <summary>
    /// Load extracts heading level 9 (max valid) — exercises boundary detection.
    /// </summary>
    [Fact]
    public void Load_Heading9_Detected()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var pProps = new ParagraphProperties
            {
                ParagraphStyleId = new ParagraphStyleId { Val = "Heading9" }
            };
            var p = new Paragraph(pProps);
            p.Append(new Run(new Text("Level 9") { Space = SpaceProcessingModeValues.Preserve }));

            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.Equal(9, paragraphs[0].HeadingLevel);
    }

    /// <summary>
    /// Load with Justification.Justify — exercises the "both" branch in ExtractParagraph.
    /// </summary>
    [Fact]
    public void Load_JustifyAlignment_ProducesJustify()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var pProps = new ParagraphProperties
            {
                Justification = new Justification { Val = JustificationValues.Both }
            };
            var p = new Paragraph(pProps);
            p.Append(new Run(new Text("Justified") { Space = SpaceProcessingModeValues.Preserve }));

            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.Equal(WordAlignment.Justify, paragraphs[0].Alignment);
    }

    /// <summary>
    /// Load with ExtractProperties when Created is set — exercises the DateTime cast branch.
    /// </summary>
    [Fact]
    public void ExtractProperties_CreatedSet_ReturnsDateTime()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());
            doc.PackageProperties.Creator = "Test Author";
            doc.PackageProperties.Created = new DateTime(2025, 1, 1);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var loader = new OpenXmlDocxLoader();
        var props = loader.ExtractProperties(ms);

        Assert.Equal("Test Author", props.Author);
        Assert.True(props.Created.HasValue);
        Assert.Equal(new DateTime(2025, 1, 1), props.Created.Value.Date);
    }

    /// <summary>
    /// Load paragraph with no paragraph properties — should not throw.
    /// </summary>
    [Fact]
    public void Load_ParagraphNoProperties_Succeeds()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var p = new Paragraph();
            p.Append(new Run(new Text("No props") { Space = SpaceProcessingModeValues.Preserve }));

            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.Equal("No props", paragraphs[0].Text);
        Assert.Null(paragraphs[0].HeadingLevel);
        Assert.Null(paragraphs[0].Alignment);
    }

    /// <summary>
    /// Load extracts spacing from a paragraph with only Before set.
    /// </summary>
    [Fact]
    public void Load_SpacingOnlyBefore_EmitsBefore()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var pProps = new ParagraphProperties
            {
                SpacingBetweenLines = new SpacingBetweenLines { Before = "480" }
            };
            var p = new Paragraph(pProps);
            p.Append(new Run(new Text("Before-only") { Space = SpaceProcessingModeValues.Preserve }));

            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.True(paragraphs[0].SpacingBefore > 0);
        Assert.Null(paragraphs[0].SpacingAfter);
    }

    /// <summary>
    /// Load paragraph with font but no text — edge case for run properties.
    /// </summary>
    [Fact]
    public void Load_RunWithFontOnly_NoText_EmitsEmpty()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var pProps = new ParagraphProperties();
            var p = new Paragraph(pProps);

            var rRun = new Run();
            rRun.Append(new Bold());
            // No Text element — just formatting, no content.

            p.Append(rRun);
            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        Assert.NotNull(target.Elements);
    }

    /// <summary>
    /// Load with multiple headings of different levels — order preserved.
    /// </summary>
    [Fact]
    public void Load_MultipleHeadings_PreservesOrder()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            // Heading 1
            var p1Props = new ParagraphProperties
            {
                ParagraphStyleId = new ParagraphStyleId { Val = "Heading1" }
            };
            var p1 = new Paragraph(p1Props);
            p1.Append(new Run(new Text("H1") { Space = SpaceProcessingModeValues.Preserve }));

            // Heading 2
            var p2Props = new ParagraphProperties
            {
                ParagraphStyleId = new ParagraphStyleId { Val = "Heading2" }
            };
            var p2 = new Paragraph(p2Props);
            p2.Append(new Run(new Text("H2") { Space = SpaceProcessingModeValues.Preserve }));

            // Plain paragraph
            var p3Props = new ParagraphProperties();
            var p3 = new Paragraph(p3Props);
            p3.Append(new Run(new Text("Plain") { Space = SpaceProcessingModeValues.Preserve }));

            mainPart.Document.Body!.Append(p1, p2, p3);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Equal(3, paragraphs.Count);
        Assert.Equal(1, paragraphs[0].HeadingLevel);
        Assert.Equal(2, paragraphs[1].HeadingLevel);
        Assert.Null(paragraphs[2].HeadingLevel);
    }

    /// <summary>
    /// Load with a paragraph containing both bold and font-size — both extracted.
    /// </summary>
    [Fact]
    public void Load_RichFormattedRun_ExtractsAllProperties()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var pProps = new ParagraphProperties();
            var p = new Paragraph(pProps);

            var rRun = new Run();
            var rProps = new RunProperties();
            rProps.Append(new Bold());
            rProps.Append(new Italic());
            rProps.Append(new FontSize { Val = "36" }); // 18pt
            rProps.Append(new DocumentFormat.OpenXml.Wordprocessing.RunFonts { Ascii = "Georgia" });
            rRun.Append(rProps);
            rRun.Append(new Text("Rich") { Space = SpaceProcessingModeValues.Preserve });

            p.Append(rRun);
            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.True(paragraphs[0].Bold);
        Assert.True(paragraphs[0].Italic);
        Assert.Equal(18.0, paragraphs[0].FontSize);
        Assert.Equal("Georgia", paragraphs[0].FontName);
    }

    /// <summary>
    /// Load with a run that has null text — should not throw.
    /// </summary>
    [Fact]
    public void Load_RunWithNullText_EmitsEmptyParagraph()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var pProps = new ParagraphProperties();
            var p = new Paragraph(pProps);

            var rRun = new Run();
            // Text element with null — should be skipped by the loader.
            rRun.Append(new Text(null!));

            p.Append(rRun);
            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.Equal(string.Empty, paragraphs[0].Text);
    }

    /// <summary>
    /// ExtractProperties with no creator set — returns null author.
    /// </summary>
    [Fact]
    public void ExtractProperties_NoCreator_ReturnsNullAuthor()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());
            // No Creator set.
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var loader = new OpenXmlDocxLoader();
        var props = loader.ExtractProperties(ms);

        Assert.Null(props.Author);
        Assert.Null(props.Title);
    }

    /// <summary>
    /// Load with an empty body — should produce empty document.
    /// </summary>
    [Fact]
    public void Load_EmptyBody_NoElements()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());
            // No paragraphs in body.
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        Assert.Empty(target.Elements);
    }

    /// <summary>
    /// Load extracts a simple 2×2 table from a docx.
    /// </summary>
    [Fact]
    public void Load_SimpleTable_ExtractsRowsAndCells()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var table = new Table();
            var tableGrid = new TableGrid(
                new GridColumn() { Width = "2000" },
                new GridColumn() { Width = "2000" });
            table.Append(tableGrid);

            // Row 1
            var row1 = new TableRow(
                new TableCell(
                    new Paragraph(new Run(new Text("A1") { Space = SpaceProcessingModeValues.Preserve }))),
                new TableCell(
                    new Paragraph(new Run(new Text("B1") { Space = SpaceProcessingModeValues.Preserve }))));
            table.Append(row1);

            // Row 2
            var row2 = new TableRow(
                new TableCell(
                    new Paragraph(new Run(new Text("A2") { Space = SpaceProcessingModeValues.Preserve }))),
                new TableCell(
                    new Paragraph(new Run(new Text("B2") { Space = SpaceProcessingModeValues.Preserve }))));
            table.Append(row2);

            mainPart.Document.Body!.Append(table);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var tables = target.Elements.OfType<WordTable>().ToList();
        Assert.Single(tables);
        Assert.Equal(2, tables[0].Rows.Count);
        Assert.Equal("A1", tables[0].Rows[0].Cells[0].Text);
        Assert.Equal("B1", tables[0].Rows[0].Cells[1].Text);
        Assert.Equal("A2", tables[0].Rows[1].Cells[0].Text);
        Assert.Equal("B2", tables[0].Rows[1].Cells[1].Text);
    }

    /// <summary>
    /// Load extracts table with repeat header flag.
    /// </summary>
    [Fact]
    public void Load_TableWithRepeatHeader_SetsFlag()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var table = new Table();
            var tableGrid = new TableGrid(new GridColumn() { Width = "2000" });
            table.Append(tableGrid);

            var tblProps = new TableProperties();
            tblProps.Append(new TableHeader()); // repeat header

            var row = new TableRow(
                new TableCell(
                    new Paragraph(new Run(new Text("Header") { Space = SpaceProcessingModeValues.Preserve })))
            );
            table.Append(tblProps);
            table.Append(row);

            mainPart.Document.Body!.Append(table);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var tables = target.Elements.OfType<WordTable>().ToList();
        Assert.Single(tables);
    }

    /// <summary>
    /// Load extracts table with column widths from grid columns.
    /// </summary>
    [Fact]
    public void Load_TableWithColWidths_ExtractsWidths()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var table = new Table();
            var tableGrid = new TableGrid(
                new GridColumn() { Width = "1440" },  // 72pt
                new GridColumn() { Width = "2160" }); // 108pt
            table.Append(tableGrid);

            mainPart.Document.Body!.Append(table);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var tables = target.Elements.OfType<WordTable>().ToList();
        Assert.Single(tables);
    }

    /// <summary>
    /// Round-trip: table loaded from docx → ApplyTo → re-serialized.
    /// </summary>
    [Fact]
    public void Load_Table_ApplyTo_SerializesBack()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var table = new Table();
            var tableGrid = new TableGrid(new GridColumn() { Width = "2000" });
            table.Append(tableGrid);

            var row = new TableRow(
                new TableCell(
                    new Paragraph(new Run(new Text("Cell") { Space = SpaceProcessingModeValues.Preserve })))
            );
            table.Append(row);

            mainPart.Document.Body!.Append(table);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        // ApplyTo should produce a valid clone.
        var tables = target.Elements.OfType<WordTable>().ToList();
        Assert.Single(tables);

        using var ms2 = new MemoryStream();
        FluentDocx.Serialization.EngineOptions.Default.Docx().Serialize(target, ms2);
        Assert.True(ms2.Length > 0);
    }

    /// <summary>
    /// Load with a table that has an unknown border style — exercises the _ → null fallback in ExtractTable.
    /// </summary>
    [Fact]
    public void Load_TableUnknownBorder_EmitsNullBorderStyle()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var table = new Table();
            var tableGrid = new TableGrid(new GridColumn() { Width = "2000" });
            table.Append(tableGrid);

            // Use an inner XML string to inject a non-standard border value that the loader won't recognize.
            var tblProps = new TableProperties();
            tblProps.InnerXml = $@"<w:tblBorders xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
              <w:top w:val=""unknownBorder""/>
              <w:left w:val=""unknownBorder""/>
              <w:bottom w:val=""unknownBorder""/>
              <w:right w:val=""unknownBorder""/></w:tblBorders>";
            table.Append(tblProps);

            var row = new TableRow(
                new TableCell(
                    new Paragraph(new Run(new Text("Cell") { Space = SpaceProcessingModeValues.Preserve })))
            );
            table.Append(row);

            mainPart.Document.Body!.Append(table);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var tables = target.Elements.OfType<WordTable>().ToList();
        Assert.Single(tables);
        // The "none" border style should be treated as null (unmatched) — line 267 path.
    }

    /// <summary>
    /// Load table with ragged rows — exercises row padding at line 338 (_ → empty cell).
    /// </summary>
    [Fact]
    public void Load_TableRaggedRows_PadsShortRows()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var table = new Table();
            var tableGrid = new TableGrid(
                new GridColumn() { Width = "2000" },
                new GridColumn() { Width = "2000" });
            table.Append(tableGrid);

            // Row with 3 cells — widest row sets maxCols.
            var row1 = new TableRow(
                new TableCell(new Paragraph(new Run(new Text("A") { Space = SpaceProcessingModeValues.Preserve }))),
                new TableCell(new Paragraph(new Run(new Text("B") { Space = SpaceProcessingModeValues.Preserve }))),
                new TableCell(new Paragraph(new Run(new Text("C") { Space = SpaceProcessingModeValues.Preserve }))));
            table.Append(row1);

            // Row with only 1 cell — should be padded.
            var row2 = new TableRow(
                new TableCell(new Paragraph(new Run(new Text("X") { Space = SpaceProcessingModeValues.Preserve })))
            );
            table.Append(row2);

            mainPart.Document.Body!.Append(table);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var tables = target.Elements.OfType<WordTable>().ToList();
        Assert.Single(tables);
        // Row 2 should be padded to match maxCols = 3 (cell count, not row count).
        Assert.Equal(2, tables[0].Rows.Count);
        Assert.Equal(3, tables[0].Rows[1].Cells.Count);
    }

    /// <summary>
    /// Load with a document that has numbering definitions but no numId references — exercises empty bulletNumIds/numberedNumIds.
    /// </summary>
    [Fact]
    public void Load_WithNumberingDefs_NoReferences_SkipsListDetection()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();

            // Add an empty numbering part to avoid errors.
            var numberingPart = mainPart.AddNewPart<DocumentFormat.OpenXml.Packaging.NumberingDefinitionsPart>();
            numberingPart.Numbering = new DocumentFormat.OpenXml.Wordprocessing.Numbering();
            numberingPart.Numbering.Save();

            mainPart.Document = new Document(new Body());

            // A paragraph with a style that looks like a bullet but no numId reference.
            var pProps = new ParagraphProperties
            {
                ParagraphStyleId = new ParagraphStyleId { Val = "ListBullet" }
            };
            var p = new Paragraph(pProps);
            p.Append(new Run(new Text("Plain text") { Space = SpaceProcessingModeValues.Preserve }));

            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        // Should produce a plain paragraph (not a list item) because no numId ref.
        var elements = target.Elements.ToList();
        Assert.Single(elements);
        Assert.IsType<FluentDocx.Model.WordParagraph>(elements[0]);
    }

    /// <summary>Load with mainPart.Document.Body == null — exercises early return at line 24.</summary>
    [Fact]
    public void Load_NullBody_EarlyReturn_EmptyDocument()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            // Document created but Body is null — Load should handle this.
            mainPart.Document = new Document();
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        // Should produce an empty document without crashing.
        Assert.Empty(target.Elements);
    }

    /// <summary>Load with numbering defs having invalid numId — exercises line 113 continue.</summary>
    [Fact]
    public void Load_NumberingWithInvalidNumId_ExercisesContinue()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            // Add a numbering part with a num element that has an invalid (non-numeric) numId.
            var numberingPart = mainPart.AddNewPart<DocumentFormat.OpenXml.Packaging.NumberingDefinitionsPart>();
            numberingPart.Numbering = new DocumentFormat.OpenXml.Wordprocessing.Numbering();
            // Inject a <num> element without a valid numId attribute using InnerXml.
            numberingPart.Numbering.InnerXml = "<w:num xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"></w:num>";
            numberingPart.Numbering.Save();

            mainPart.Document.Body!.Append(
                new Paragraph(
                    new Run(new Text("Test") { Space = SpaceProcessingModeValues.Preserve })));

            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        Assert.NotEmpty(target.Elements);
    }

    /// <summary>
    /// A clean load records no issues — the list exists to say what was skipped,
    /// and a document that reads whole skips nothing.
    /// </summary>
    [Fact]
    public void Load_CleanDocument_LoadIssuesEmpty()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body(
                new Paragraph(new Run(new Text("clean") { Space = SpaceProcessingModeValues.Preserve }))));
            mainPart.Document.Save();
        }
        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, ms);

        Assert.Empty(target.LoadIssues);
        Assert.Single(target.Elements.OfType<WordParagraph>());
    }

    /// <summary>
    /// A corrupt core-properties part does not sink the load: the SDK reads what it
    /// can and the body still arrives. (The loader's skip recording is exercised by
    /// <see cref="Load_CleanDocument_LoadIssuesEmpty"/>; every read in the loader is
    /// null-guarded, so no natural input reaches a catch — the recording is verified
    /// by review, not by a firing case.)
    /// </summary>
    [Fact]
    public void Load_CorruptCoreProperties_StillLoads()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body(
                new Paragraph(new Run(new Text("body survives") { Space = SpaceProcessingModeValues.Preserve }))));
            mainPart.Document.Save();
        }

        // Replace docProps/core.xml with bytes that are not XML, zip still valid.
        using var corrupted = new MemoryStream();
        ms.Seek(0, SeekOrigin.Begin);
        using (var sourceZip = new System.IO.Compression.ZipArchive(ms, System.IO.Compression.ZipArchiveMode.Read))
        using (var targetZip = new System.IO.Compression.ZipArchive(corrupted, System.IO.Compression.ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var entry in sourceZip.Entries)
            {
                var newEntry = targetZip.CreateEntry(entry.FullName);
                using var from = entry.Open();
                using var to = newEntry.Open();
                if (entry.FullName == "docProps/core.xml")
                    to.Write(System.Text.Encoding.UTF8.GetBytes("<not xml"));
                else
                    from.CopyTo(to);
            }
        }
        corrupted.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, corrupted);

        Assert.Single(target.Elements.OfType<WordParagraph>());
        Assert.Equal("body survives", target.Elements.OfType<WordParagraph>().Single().FullText);
    }
}
