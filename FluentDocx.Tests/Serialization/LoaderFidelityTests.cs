using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// The load keeps what the package states: a run's own formatting stays on the run, a
/// cell keeps its paragraphs as paragraphs and its own borders, and a named style the
/// body references is registered so a renderer resolves it the way Word shows it.
/// </summary>
public sealed class LoaderFidelityTests
{
    /// <summary>Loads a package built by <paramref name="build"/> and returns its body paragraphs.</summary>
    private static List<WordParagraph> LoadParagraphs(Action<Body> build)
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());
            build(mainPart.Document.Body!);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, ms);
        return target.Elements.OfType<WordParagraph>().ToList();
    }

    /// <summary>Loads a package built by <paramref name="build"/> with a styles part carrying <paramref name="styles"/>.</summary>
    private static (WordDocument Doc, List<WordParagraph> Paragraphs) LoadWithStyles(
        Action<Body> build, params Style[] styles)
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());
            build(mainPart.Document.Body!);

            var stylesPart = mainPart.AddNewPart<StyleDefinitionsPart>();
            stylesPart.Styles = new Styles([.. styles]);

            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, ms);
        return (target, target.Elements.OfType<WordParagraph>().ToList());
    }

    /// <summary>A run stating bold, size, family and colour — the four a Word CV title carries.</summary>
    [Fact]
    public void Load_RunKeepsItsOwnFormatting()
    {
        var paragraphs = LoadParagraphs(body =>
        {
            var run = new Run(
                new RunProperties(
                    new Bold(),
                    new FontSize { Val = "36" },
                    new RunFonts { Ascii = "Georgia" },
                    new Color { Val = "1F4E79" }),
                new Text("Title"));
            body.Append(new Paragraph(run));
        });

        var paragraph = Assert.Single(paragraphs);
        var run = Assert.Single(paragraph.Runs);

        Assert.True(run.Bold);
        Assert.Equal(18.0, run.FontSize);
        Assert.Equal("Georgia", run.FontName);
        Assert.Equal(WordColor.FromHex("1F4E79"), run.Color);
    }

    /// <summary>
    /// Two runs in one paragraph disagree — a bold label followed by plain text — and
    /// the disagreement survives the load instead of flattening to the paragraph.
    /// </summary>
    [Fact]
    public void Load_MixedRuns_KeepTheirDisagreement()
    {
        var paragraphs = LoadParagraphs(body =>
        {
            body.Append(new Paragraph(
                new Run(new RunProperties(new Bold()), new Text("Bold")),
                new Run(new Text(" plain"))));
        });

        var paragraph = Assert.Single(paragraphs);
        Assert.Equal(2, paragraph.Runs.Count);
        Assert.True(paragraph.Runs[0].Bold);

        // The plain run states nothing — null, not false — and the paragraph no longer
        // hoists the bold across it, so the resolver leaves it plain.
        Assert.Null(paragraph.Runs[1].Bold);
        Assert.False(paragraph.Bold);
        Assert.Equal("Bold plain", paragraph.FullText);
    }

    /// <summary>A flag carrying an off value says "not here" — it must not inherit the paragraph's.</summary>
    [Fact]
    public void Load_RunWithOffValue_ReadsFalse()
    {
        var paragraphs = LoadParagraphs(body =>
        {
            body.Append(new Paragraph(
                new Run(
                    new RunProperties(new Bold { Val = false }, new Italic()),
                    new Text("x"))));
        });

        var run = Assert.Single(Assert.Single(paragraphs).Runs);
        Assert.False(run.Bold);
        Assert.True(run.Italic);
    }

    /// <summary>An italic run and an underline style survive on the run that states them.</summary>
    [Fact]
    public void Load_RunDecorations_StayOnTheRun()
    {
        var paragraphs = LoadParagraphs(body =>
        {
            body.Append(new Paragraph(
                new Run(
                    new RunProperties(
                        new Italic(),
                        new Underline { Val = UnderlineValues.Wave },
                        new Highlight { Val = HighlightColorValues.Yellow }),
                    new Text("x"))));
        });

        var run = Assert.Single(Assert.Single(paragraphs).Runs);
        Assert.True(run.Italic);
        Assert.Equal(WordUnderline.Wave, run.UnderlineStyle);
        Assert.Equal(WordHighlight.Yellow, run.Highlight);
    }

    /// <summary>A cell carrying three paragraphs keeps three paragraphs, each with its runs.</summary>
    [Fact]
    public void Load_CellKeepsItsParagraphs()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());
            mainPart.Document.Body!.Append(new Table(
                new TableProperties(),
                new TableGrid(new GridColumn { Width = "4000" }, new GridColumn { Width = "4000" }),
                new TableRow(
                    new TableCell(
                        new Paragraph(new Run(new Text("first"))),
                        new Paragraph(new Run(new RunProperties(new Bold()), new Text("second")))),
                    new TableCell(new Paragraph(new Run(new Text("right")))))));
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, ms);

        var table = Assert.Single(target.Elements.OfType<WordTable>());
        var cell = table.Rows[0].Cells[0];

        Assert.Equal(2, cell.Elements.Count);
        Assert.True(cell.Elements[1] is WordParagraph { Runs: [{ Bold: true }] });
        Assert.Equal("firstsecond", cell.Text);
    }

    /// <summary>A cell's own <c>w:tcBorders</c> survive per side — a rule on one edge is one edge.</summary>
    [Fact]
    public void Load_CellBorders_StayPerSide()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());
            mainPart.Document.Body!.Append(new Table(
                new TableProperties(),
                new TableGrid(new GridColumn { Width = "8000" }),
                new TableRow(
                    new TableCell(
                        new TableCellProperties(
                            new TableCellBorders(
                                new TopBorder { Val = BorderValues.Single, Color = "000000" },
                                new BottomBorder { Val = BorderValues.Nil })),
                        new Paragraph(new Run(new Text("x")))))));
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, ms);

        var cell = Assert.Single(target.Elements.OfType<WordTable>()).Rows[0].Cells[0];

        Assert.Equal(WordBorder.Single, cell.ResolveBorder(WordBorderSide.Top).Style);
        Assert.Equal(WordBorder.None, cell.ResolveBorder(WordBorderSide.Bottom).Style);
        Assert.Equal(WordBorder.None, cell.ResolveBorder(WordBorderSide.Left).Style);
    }

    /// <summary>
    /// A paragraph naming a style the package defines resolves through it: the style is
    /// registered under the id the body names, and its size, family and colour carry.
    /// </summary>
    [Fact]
    public void Load_ReferencedStyle_IsRegistered()
    {
        var cvTitle = new Style(new StyleName { Val = "CV Title" })
        {
            Type = StyleValues.Paragraph,
            StyleId = "CVTitle",
        };
        cvTitle.Append(new StyleRunProperties(
            new Bold(),
            new FontSize { Val = "52" },
            new RunFonts { Ascii = "Calibri" },
            new Color { Val = "2E74B5" }));

        var (doc, paragraphs) = LoadWithStyles(
            body => body.Append(new Paragraph(
                new ParagraphProperties(new ParagraphStyleId { Val = "CVTitle" }),
                new Run(new Text("Name")))),
            cvTitle);

        using (doc)
        {
            var paragraph = Assert.Single(paragraphs);
            Assert.Equal("CVTitle", paragraph.StyleName);

            var style = Assert.Single(doc.Model.Styles);
            Assert.Equal("CVTitle", style.Key);
            Assert.True(style.Value.Bold);
            Assert.Equal(26.0, style.Value.FontSize);
            Assert.Equal("Calibri", style.Value.FontName);
            Assert.Equal(WordColor.FromHex("2E74B5"), style.Value.Color);
        }
    }

    /// <summary>A style the body never names stays out — the package's unused built-ins do not travel.</summary>
    [Fact]
    public void Load_UnreferencedStyle_IsNotRegistered()
    {
        var (doc, _) = LoadWithStyles(
            body => body.Append(new Paragraph(new Run(new Text("x")))),
            new Style(new StyleName { Val = "Unused" }) { Type = StyleValues.Paragraph, StyleId = "Unused" });

        using (doc)
        {
            Assert.Empty(doc.Model.Styles);
        }
    }

    /// <summary>A package without a styles part loads — the styles pass is best-effort.</summary>
    [Fact]
    public void Load_WithoutStylesPart_StillLoads()
    {
        var paragraphs = LoadParagraphs(body => body.Append(new Paragraph(new Run(new Text("x")))));
        Assert.Single(paragraphs);
    }

    /// <summary>Loads a package built by <paramref name="build"/> and returns its body elements, in order.</summary>
    private static IReadOnlyList<WordElement> LoadBody(Action<Body> build)
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());
            build(mainPart.Document.Body!);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, ms);
        return target.Elements;
    }

    /// <summary>
    /// A document whose paragraphs and tables interleave loads interleaved: the body is
    /// walked once in document order, so a sweep per element type cannot move a table
    /// behind every paragraph.
    /// </summary>
    [Fact]
    public void Load_InterleavedParagraphsAndTables_KeepDocumentOrder()
    {
        var elements = LoadBody(body =>
        {
            body.Append(new Paragraph(new Run(new Text("one"))));
            body.Append(new Table(
                new TableGrid(new GridColumn { Width = "4000" }, new GridColumn { Width = "4000" }),
                new TableRow(new TableCell(new Paragraph(new Run(new Text("cell")))))));
            body.Append(new Paragraph(new Run(new Text("two"))));
        });

        Assert.Equal(
            [typeof(WordParagraph), typeof(WordTable), typeof(WordParagraph)],
            elements.Select(element => element.GetType()));
    }

    /// <summary>
    /// A cell stating <c>w:gridSpan</c> keeps the span on the model cell, and the row is
    /// not padded past the grid: a spanned cell already covers the columns it names, and
    /// a padded cell beside it would give the row one column too many.
    /// </summary>
    [Fact]
    public void Load_ColumnSpan_StaysOnTheCell_WithoutPaddingPastTheGrid()
    {
        var elements = LoadBody(body =>
        {
            body.Append(new Table(
                new TableGrid(new GridColumn { Width = "7297" }, new GridColumn { Width = "3483" }),
                new TableRow(
                    new TableCell(new Paragraph(new Run(new Text("a")))),
                    new TableCell(new Paragraph(new Run(new Text("b"))))),
                new TableRow(
                    new TableCell(
                        new TableCellProperties(new GridSpan { Val = 2 }),
                        new Paragraph(new Run(new Text("wide")))))));
        });

        var table = Assert.Single(elements.OfType<WordTable>());
        Assert.Equal([7297 / 20.0, 3483 / 20.0], table.ColumnWidthValues);

        var rows = table.Rows;
        Assert.Equal(2, rows[0].Cells.Count);
        Assert.Single(rows[1].Cells);
        Assert.Equal(2, rows[1].Cells[0].ColSpan);
    }

    /// <summary>A row shorter than the grid is padded to the grid's columns — one cell per missing column.</summary>
    [Fact]
    public void Load_ShortRow_IsPadded_ToTheGridColumnCount()
    {
        var elements = LoadBody(body =>
        {
            body.Append(new Table(
                new TableGrid(new GridColumn { Width = "4000" }, new GridColumn { Width = "4000" }),
                new TableRow(
                    new TableCell(new Paragraph(new Run(new Text("a")))),
                    new TableCell(new Paragraph(new Run(new Text("b"))))),
                new TableRow(new TableCell(new Paragraph(new Run(new Text("short")))))));
        });

        var table = Assert.Single(elements.OfType<WordTable>());
        Assert.Equal(2, table.Rows[1].Cells.Count);
        Assert.Equal(1, table.Rows[1].Cells[0].ColSpan);
        Assert.Equal(string.Empty, table.Rows[1].Cells[1].Text);
    }
}