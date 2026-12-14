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

    /// <summary>
    /// Loads a package shaped like a generated CV: a ListBullet style carrying the
    /// numbering, docDefaults carrying the spacing, and a numbering part mapping the
    /// numId to a bullet — the three layers Word puts under a paragraph's own pPr.
    /// </summary>
    private static WordDocument LoadBulletPackage(Paragraph paragraph)
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body(paragraph));
            mainPart.Document.Save();

            var stylesPart = mainPart.AddNewPart<StyleDefinitionsPart>();
            stylesPart.Styles = new Styles(
                new DocDefaults(
                    new ParagraphPropertiesDefault(
                        new ParagraphPropertiesBaseStyle(
                            new SpacingBetweenLines { After = "200", Line = "276" }))),
                new Style
                {
                    Type = StyleValues.Paragraph,
                    StyleId = "ListBullet",
                    StyleParagraphProperties = new StyleParagraphProperties(
                        new NumberingProperties(
                            new NumberingLevelReference { Val = 0 },
                            new NumberingId { Val = 1 })),
                });

            var numberingPart = mainPart.AddNewPart<NumberingDefinitionsPart>();
            var abstractNum = new AbstractNum { AbstractNumberId = 8 };
            abstractNum.Append(new Level(
                new NumberingFormat { Val = NumberFormatValues.Bullet }));
            var numbering = new Numbering(abstractNum);
            numbering.Append(new NumberingInstance
            {
                NumberID = 1,
                AbstractNumId = new AbstractNumId { Val = 8 },
            });
            numberingPart.Numbering = numbering;
        }

        ms.Seek(0, SeekOrigin.Begin);
        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, ms);
        return target;
    }

    /// <summary>A paragraph wearing the ListBullet style, nothing of its own.</summary>
    private static Paragraph BulletParagraph() => new(
        new ParagraphProperties(new ParagraphStyleId { Val = "ListBullet" }),
        new Run(new Text("a bullet")));

    [Fact]
    public void Load_StyleCarriedBullet_LoadsAsABulletListItemWithInheritedSpacing()
    {
        var target = LoadBulletPackage(BulletParagraph());

        var item = Assert.Single(target.Elements.OfType<WordListItem>());

        Assert.False(item.IsNumbered);
        // docDefaults state after=200 twips and line=276 auto; the item inherits both.
        Assert.Equal(10.0, item.SpacingAfter);
        Assert.Equal(276 / 240.0, item.LineSpacing);
    }

    [Fact]
    public void Load_DirectSpacing_OverridesTheInheritedOne()
    {
        var paragraph = BulletParagraph();
        paragraph.ParagraphProperties!.SpacingBetweenLines =
            new SpacingBetweenLines { After = "400" };

        var target = LoadBulletPackage(paragraph);

        var item = Assert.Single(target.Elements.OfType<WordListItem>());
        Assert.Equal(20.0, item.SpacingAfter);
    }

    [Fact]
    public void Load_DocDefaultsSpacing_InheritsIntoPlainParagraphs()
    {
        var target = LoadBulletPackage(new Paragraph(
            new Run(new Text("plain body"))));

        var paragraph = Assert.Single(target.Elements.OfType<WordParagraph>());
        Assert.Equal(10.0, paragraph.SpacingAfter);
        Assert.Equal(276 / 240.0, paragraph.LineSpacing);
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
            // The leading space carries xml:space="preserve" because that is what Word
            // writes for a space it means to show: a w:t without it has its edge
            // whitespace stripped, and " plain" would arrive as "plain".
            body.Append(new Paragraph(
                new Run(new RunProperties(new Bold()), new Text("Bold")),
                new Run(new Text(" plain") { Space = SpaceProcessingModeValues.Preserve })));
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

    /// <summary>
    /// A <c>w:t</c> without <c>xml:space="preserve"</c> has its edge whitespace stripped
    /// by Word, so the model must not hold it — a space the source never showed, written
    /// back as preserved, lands on the page and reflows every line below it.
    /// </summary>
    [Fact]
    public void Load_UnpreservedEdgeWhitespace_IsTrimmed()
    {
        var paragraphs = LoadParagraphs(body =>
        {
            body.Append(new Paragraph(
                new Run(new Text("A ") { Space = SpaceProcessingModeValues.Preserve }),
                new Run(new Text("B")),
                new Run(new Text(" C"))));
        });

        var paragraph = Assert.Single(paragraphs);

        // "A " is preserved and keeps its space; " C" states nothing and arrives as "C",
        // which is what Word shows for it.
        Assert.Equal("A BC", paragraph.FullText);
    }

    /// <summary>
    /// The strip stops at XML's four whitespace characters. A non-breaking space is not
    /// one of them however <see cref="char.IsWhiteSpace(char)"/> calls it, and trimming
    /// it glued the words it separated together on a real CV.
    /// </summary>
    [Fact]
    public void Load_NonBreakingSpaceAtRunEdge_IsKept()
    {
        var paragraphs = LoadParagraphs(body =>
        {
            body.Append(new Paragraph(
                new Run(new Text("gRPC")),
                new Run(new Text("\u00a0retenu\u00a0(Windows)"))));
        });

        var paragraph = Assert.Single(paragraphs);
        Assert.Equal("gRPC\u00a0retenu\u00a0(Windows)", paragraph.FullText);
    }

    /// <summary>
    /// The paragraph mark's block is a full run-property block, not only a face and a
    /// size. The weight, the colour and the underline of the pilcrow travelled with it
    /// or not at all, and a document Word had formatted that way lost all three on every
    /// paragraph.
    /// </summary>
    [Fact]
    public void Load_ParagraphMark_KeepsItsWeightColourAndUnderline()
    {
        var paragraphs = LoadParagraphs(body =>
        {
            body.Append(new Paragraph(
                new ParagraphProperties(new ParagraphMarkRunProperties(
                    new RunFonts { Ascii = "Arial" },
                    new Bold(),
                    new Color { Val = "333399" },
                    new Underline { Val = UnderlineValues.Single })),
                new Run(new Text("text."))));
        });

        var paragraph = Assert.Single(paragraphs);

        Assert.Equal("Arial", paragraph.MarkFontName);
        Assert.True(paragraph.MarkBold);
        Assert.Equal("333399", paragraph.MarkColor?.Hex);
        Assert.Equal(WordUnderline.Single, paragraph.MarkUnderline);
        Assert.Null(paragraph.MarkItalic);
    }

    /// <summary>Loads <paramref name="body"/>, writes it back and returns the written <c>w:pPr</c>.</summary>
    private static ParagraphProperties RoundTrip(Body body)
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(body);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, ms);
        using (target)
        {
            using var output = new MemoryStream();
            new OpenXmlDocxSerializer().Serialize(target, output);
            output.Seek(0, SeekOrigin.Begin);

            using var written = WordprocessingDocument.Open(output, false);
            return written.MainDocumentPart!.Document!
                .Elements<Body>().Single()
                .Elements<Paragraph>().Single()
                .ParagraphProperties!;
        }
    }

    /// <summary>The mark's own statements come back out of the package, in schema order.</summary>
    [Fact]
    public void RoundTrip_ParagraphMark_StatesWhatTheSourceStated()
    {
        var pPr = RoundTrip(new Body(
            new Paragraph(
                new ParagraphProperties(new ParagraphMarkRunProperties(
                    new RunFonts { Ascii = "Arial" },
                    new Bold(),
                    new Color { Val = "333399" },
                    new Underline { Val = UnderlineValues.Single })),
                new Run(new Text("text.")))));

        var mark = pPr!.ParagraphMarkRunProperties;

        Assert.NotNull(mark);

        // CT_RPr is a sequence: w:b follows w:rFonts, w:color the decorations, w:u the
        // size. A block written out of order is a document the schema rejects.
        Assert.Equal(
            ["rFonts", "b", "color", "u"],
            mark!.Elements().Select(e => e.LocalName));
    }

    /// <summary>
    /// A run's complex-script weight and slant are separate statements from its weight
    /// and slant: <c>w:bCs</c> and <c>w:iCs</c> are what a right-to-left script takes,
    /// and Word writes them beside every bold run.
    /// </summary>
    [Fact]
    public void Load_Run_KeepsItsComplexScriptWeightAndSlant()
    {
        var paragraphs = LoadParagraphs(body =>
        {
            body.Append(new Paragraph(
                new Run(new RunProperties(
                    new Bold(),
                    new BoldComplexScript(),
                    new ItalicComplexScript()), new Text("text."))));
        });

        var paragraph = Assert.Single(paragraphs);
        var run = Assert.Single(paragraph.Runs);

        Assert.True(run.BoldComplexScript);
        Assert.True(run.ItalicComplexScript);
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

    /// <summary>A run stating the complex-script size and the proofing language keeps both.</summary>
    [Fact]
    public void Load_RunStatesSzCsAndLanguage_TheyStayOnTheRun()
    {
        var paragraphs = LoadParagraphs(body =>
        {
            body.Append(new Paragraph(
                new Run(
                    new RunProperties(
                        new FontSize { Val = "28" },
                        new FontSizeComplexScript { Val = "28" },
                        new Languages { Val = "en-US" }),
                    new Text("x"))));
        });

        var run = Assert.Single(Assert.Single(paragraphs).Runs);
        Assert.Equal(14.0, run.FontSizeCs);
        Assert.Equal("en-US", run.Language);
    }

    /// <summary>A paragraph mark stating the complex-script size and language keeps both.</summary>
    [Fact]
    public void Load_ParagraphMarkStatesSzCsAndLanguage_TheyStayOnTheMark()
    {
        var paragraphs = LoadParagraphs(body =>
        {
            body.Append(new Paragraph(
                new ParagraphProperties(
                    new ParagraphMarkRunProperties(
                        new FontSizeComplexScript { Val = "28" },
                        new Languages { Val = "en-US" })),
                new Run(new Text("x"))));
        });

        var paragraph = Assert.Single(paragraphs);
        Assert.Equal(14.0, paragraph.MarkFontSizeCs);
        Assert.Equal("en-US", paragraph.MarkLanguage);
    }

    /// <summary>
    /// Both survive the full round trip: the re-saved document states the complex-script
    /// size and the proofing language the source stated, on the run and on the mark.
    /// </summary>
    [Fact]
    public void RoundTrip_RunAndMarkSzCsAndLanguage_StayInTheOutput()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body(
                new Paragraph(
                    new ParagraphProperties(
                        new ParagraphMarkRunProperties(
                            new FontSizeComplexScript { Val = "28" },
                            new Languages { Val = "en-US" })),
                    new Run(
                        new RunProperties(
                            new FontSizeComplexScript { Val = "28" },
                            new Languages { Val = "en-US" }),
                        new Text("x")))));
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var loaded = WordDocument.Create();
        new OpenXmlDocxLoader().Load(loaded, ms);
        using (loaded)
        {
            using var output = new MemoryStream();
            new OpenXmlDocxSerializer().Serialize(loaded, output);
            output.Seek(0, SeekOrigin.Begin);

            using var check = WordprocessingDocument.Open(output, false);
            var paragraph = check.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().Single();

            var mark = paragraph.ParagraphProperties!.ParagraphMarkRunProperties!;
            Assert.Equal("28", mark.GetFirstChild<FontSizeComplexScript>()!.Val!.Value);
            Assert.Equal("en-US", mark.GetFirstChild<Languages>()!.Val!.Value);

            var rPr = paragraph.Elements<Run>().Single().RunProperties!;
            Assert.Equal("28", rPr.FontSizeComplexScript!.Val!.Value);
            Assert.Equal("en-US", rPr.Languages!.Val!.Value);
        }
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

    /// <summary>
    /// The level a paragraph sits at (<c>w:ilvl</c>) travels with it: a deeper bullet
    /// keeps its level, so the round trip writes the same level back and the deeper
    /// indent and glyph come with it.
    /// </summary>
    [Fact]
    public void Load_ListParagraphs_keep_their_numbering_level()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());
            mainPart.Document.Body!.AppendChild(new Paragraph(
                new ParagraphProperties(
                    new NumberingProperties(
                        new NumberingLevelReference { Val = 1 },
                        new NumberingId { Val = 1 })),
                new Run(new Text("deep"))));

            var numberingPart = mainPart.AddNewPart<NumberingDefinitionsPart>();
            numberingPart.FeedData(new MemoryStream(System.Text.Encoding.UTF8.GetBytes(
                """
                <?xml version="1.0" encoding="utf-8"?>
                <w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:abstractNum w:abstractNumId="0">
                    <w:lvl w:ilvl="1">
                      <w:start w:val="1"/>
                      <w:numFmt w:val="bullet"/>
                      <w:lvlText w:val="o"/>
                      <w:lvlJc w:val="left"/>
                      <w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr>
                    </w:lvl>
                  </w:abstractNum>
                  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
                </w:numbering>
                """
            )));
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);
        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, ms);

        var item = Assert.Single(target.Elements.OfType<WordListItem>());
        Assert.Equal(1, item.IndentLevel);
        Assert.Equal(72, item.LeftIndent!.Value, precision: 3); // 1440 twips
        Assert.Equal(18, item.HangingIndent!.Value, precision: 3); // 360 twips
    }

    /// <summary>
    /// The round trip keeps the level and its glyph: a level-1 bullet written back
    /// names the Courier New circle at <c>w:ilvl</c> 1, not the outer Symbol bullet.
    /// </summary>
    [Fact]
    public void A_round_trip_keeps_the_list_level_and_its_glyph()
    {
        var doc = WordDocument.Create();
        doc.AddBullet("outer");
        var item = doc.Model.Elements.OfType<WordListItem>().Single();
        item.IndentLevel = 1;
        item.LeftIndent = 72;
        item.HangingIndent = 18;

        var path = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName() + ".docx");
        try
        {
            doc.SaveAs(path);
            using var loaded = WordDocument.Load(path);
            var round = Assert.Single(loaded.Model.Elements.OfType<WordListItem>());
            Assert.Equal(1, round.IndentLevel);
            Assert.Equal(72, round.LeftIndent!.Value, precision: 3);

            using var package = WordprocessingDocument.Open(path, false);
            var numbering = package.MainDocumentPart!.NumberingDefinitionsPart!
                .Numbering!.OuterXml;
            var body = package.MainDocumentPart!.Document!.OuterXml;
            // OuterXml serializes the attribute with a trailing space before the
            // slash, so the match is on the element's opening, not its closing.
            Assert.Contains("<w:ilvl w:val=\"1\"", body);
            Assert.Contains("Courier New", numbering);
        }
        finally
        {
            File.Delete(path);
        }
    }

    /// <summary>
    /// A bullet's indent comes from the numbering level, not the engine's convention:
    /// the marker hangs at left-hanging and the wrapped text sits at left, the way
    /// Word wraps a list — the width every wrapped line is measured at follows.
    /// </summary>
    [Fact]
    public void Load_ListItems_carry_the_numbering_levels_indent()
    {
        var path = Path.Combine(AppContext.BaseDirectory, "Assets",
            "BADIS_Bacem_CV_chauffeur_navette_python.docx");
        using var doc = WordDocument.Load(path);

        var bullets = doc.Elements.OfType<WordListItem>().Where(li => !li.IsNumbered).ToList();
        Assert.NotEmpty(bullets);

        // The asset's bullet level states left 360 with hanging 360 twips — the
        // indents come back in points, as the numbering part states them.
        Assert.All(bullets, li =>
        {
            Assert.NotNull(li.LeftIndent);
            Assert.Equal(18, li.LeftIndent!.Value, precision: 3);
            Assert.Equal(18, li.HangingIndent ?? 0, precision: 3);
        });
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

    // ---- document defaults (w:docDefaults) ----

    /// <summary>
    /// Renders <paramref name="doc"/> to .docx bytes, loads them back, and returns the
    /// re-saved package's styles part — the round-trip a re-save actually performs.
    /// </summary>
    private static Styles RoundTripStyles(WordDocument doc)
    {
        using var outStream = new MemoryStream();
        new OpenXmlDocxSerializer().Serialize(doc, outStream);
        outStream.Seek(0, SeekOrigin.Begin);

        using var reloaded = WordprocessingDocument.Open(outStream, false);
        return reloaded.MainDocumentPart!.StyleDefinitionsPart!.Styles!;
    }

    /// <summary>
    /// A source whose <c>w:pPrDefault</c> is empty comes back stating no spacing. The
    /// template Word's package would otherwise be written under states 10pt after and a
    /// 1.15 line, and stamping those on a document that never asked for them gives every
    /// paragraph space the source did not.
    /// </summary>
    [Fact]
    public void Load_EmptyPPrDefault_RoundTrips_WithoutInventedSpacing()
    {
        using var doc = WordDocument.Create();
        doc.AddParagraph("plain");

        // The package is built with a styles part carrying an empty pPrDefault, which is
        // what a document written by anything other than Word's template looks like.
        using var package = new MemoryStream();
        using (var word = WordprocessingDocument.Create(package, WordprocessingDocumentType.Document))
        {
            var mainPart = word.AddMainDocumentPart();
            mainPart.Document = new Document(new Body(new Paragraph(new Run(new Text("plain")))));
            mainPart.Document.Save();

            var stylesPart = mainPart.AddNewPart<StyleDefinitionsPart>();
            stylesPart.Styles = new Styles(new DocDefaults(new ParagraphPropertiesDefault()));
        }

        package.Seek(0, SeekOrigin.Begin);
        var loaded = WordDocument.Create();
        new OpenXmlDocxLoader().Load(loaded, package);

        using (loaded)
        {
            var styles = RoundTripStyles(loaded);
            var pPrDefault = styles.GetFirstChild<DocDefaults>()!
                .GetFirstChild<ParagraphPropertiesDefault>()!;

            Assert.Null(pPrDefault.GetFirstChild<ParagraphPropertiesBaseStyle>()?
                .GetFirstChild<SpacingBetweenLines>());
        }
    }

    /// <summary>
    /// A source that states its defaults keeps them through a re-save: the spacing and
    /// the size travel, rather than being replaced by the template's.
    /// </summary>
    [Fact]
    public void Load_StatedDocDefaults_RoundTrip_CarryTheSourceSpacingAndSize()
    {
        using var package = new MemoryStream();
        using (var word = WordprocessingDocument.Create(package, WordprocessingDocumentType.Document))
        {
            var mainPart = word.AddMainDocumentPart();
            mainPart.Document = new Document(new Body(new Paragraph(new Run(new Text("plain")))));
            mainPart.Document.Save();

            var stylesPart = mainPart.AddNewPart<StyleDefinitionsPart>();
            stylesPart.Styles = new Styles(
                new DocDefaults(
                    new RunPropertiesDefault(
                        new RunPropertiesBaseStyle(new FontSize { Val = "24" })),
                    new ParagraphPropertiesDefault(
                        new ParagraphPropertiesBaseStyle(
                            new SpacingBetweenLines
                            {
                                Before = "120",
                                After = "240",
                                Line = "360",
                                LineRule = LineSpacingRuleValues.AtLeast,
                            }))),
                new Style(new StyleName { Val = "Normal" })
                {
                    Type = StyleValues.Paragraph,
                    StyleId = "Normal",
                });
        }

        package.Seek(0, SeekOrigin.Begin);
        var loaded = WordDocument.Create();
        new OpenXmlDocxLoader().Load(loaded, package);

        using (loaded)
        {
            var styles = RoundTripStyles(loaded);
            var defaults = styles.GetFirstChild<DocDefaults>()!;

            var spacing = defaults.GetFirstChild<ParagraphPropertiesDefault>()!
                .GetFirstChild<ParagraphPropertiesBaseStyle>()!
                .GetFirstChild<SpacingBetweenLines>()!;
            Assert.Equal("120", spacing.Before?.Value);
            Assert.Equal("240", spacing.After?.Value);
            Assert.Equal("360", spacing.Line?.Value);
            Assert.Equal("atLeast", spacing.LineRule?.ToString());

            var size = defaults.GetFirstChild<RunPropertiesDefault>()!
                .GetFirstChild<RunPropertiesBaseStyle>()!
                .GetFirstChild<FontSize>()!;
            Assert.Equal("24", size.Val);
        }
    }

    /// <summary>
    /// A document that was created rather than loaded keeps Word's template defaults —
    /// the round-trip rule must not reach a document that never had a source package.
    /// </summary>
    [Fact]
    public void Create_RoundTrips_KeepingWordTemplateDefaults()
    {
        using var doc = WordDocument.Create();
        doc.AddParagraph("plain");

        var styles = RoundTripStyles(doc);
        var spacing = styles.GetFirstChild<DocDefaults>()!
            .GetFirstChild<ParagraphPropertiesDefault>()!
            .GetFirstChild<ParagraphPropertiesBaseStyle>()!
            .GetFirstChild<SpacingBetweenLines>()!;

        Assert.Equal("200", spacing.After?.Value);
        Assert.Equal("276", spacing.Line?.Value);
    }

    /// <summary>
    /// A paragraph drawing a line under itself keeps the side. A document separates its
    /// sections with <c>w:pBdr/w:bottom</c> on an otherwise empty paragraph rather than
    /// with a rule element, so the side has to survive the load or the divider is gone on
    /// the re-save.
    /// </summary>
    [Fact]
    public void Load_ParagraphBottomBorder_KeepsTheSide()
    {
        var elements = LoadBody(body =>
        {
            body.Append(new Paragraph(
                new ParagraphProperties(
                    new ParagraphBorders(
                        new BottomBorder { Val = BorderValues.Single, Size = 4, Space = 1 })),
                new Run(new Text(""))));
        });

        var paragraph = Assert.Single(elements.OfType<WordParagraph>());
        Assert.True(paragraph.BorderSides.ContainsKey(WordBorderSide.Bottom));
        Assert.Equal(WordBorder.Single, paragraph.BorderSides[WordBorderSide.Bottom].Style);
    }

    /// <summary>
    /// A paragraph's stated border comes back as <c>w:pBdr</c>, in the position
    /// <c>CT_PPr</c>'s sequence puts it — after <c>w:widowControl</c> and before
    /// <c>w:tabs</c>, <c>w:spacing</c> and <c>w:ind</c>.
    /// </summary>
    [Fact]
    public void Create_ParagraphBorder_RoundTrips_IntoPBdr()
    {
        using var doc = WordDocument.Create();
        var stated = new WordParagraph("rule")
        {
            // Properties on both sides of w:pBdr in CT_PPr's sequence, so the position
            // the serializer chose is the thing under test rather than an absent one.
            SpacingAfter = 6,
            Alignment = WordAlignment.Center,
        };
        stated.Borders(WordBorderSide.Bottom, WordBorder.Single);
        doc.AddElement(stated);

        using var outStream = new MemoryStream();
        new OpenXmlDocxSerializer().Serialize(doc, outStream);
        outStream.Seek(0, SeekOrigin.Begin);

        using var reloaded = WordprocessingDocument.Open(outStream, false);
        var paragraph = reloaded.MainDocumentPart!.Document!.Body!
            .Elements<Paragraph>().Single();

        var borders = paragraph.ParagraphProperties!.GetFirstChild<ParagraphBorders>()!;
        var bottom = borders.GetFirstChild<BottomBorder>()!;

        Assert.Equal("single", bottom.Val?.ToString());
        Assert.Equal("000000", bottom.Color?.Value);

        // CT_PPr is a sequence: pBdr precedes tabs, spacing, ind and jc.
        var children = paragraph.ParagraphProperties!.ChildElements.ToList();
        var borderAt = children.IndexOf(borders);
        var spacingAt = children.FindIndex(child =>
            child is SpacingBetweenLines or Justification);

        Assert.True(borderAt >= 0, "w:pBdr was not emitted.");
        Assert.True(spacingAt >= 0, "the paragraph's own spacing and alignment were not emitted.");
        Assert.True(borderAt < spacingAt,
            $"w:pBdr landed after w:spacing/w:jc ({borderAt} >= {spacingAt}).");
    }

    /// <summary>
    /// A cell shaded <c>w:fill="auto"</c> keeps its table. <c>auto</c> is a legal
    /// <c>ST_HexColorAuto</c> value stating no fill; reading it as a hex triplet throws,
    /// and the load's best-effort per-element catch would take the whole table with it.
    /// </summary>
    [Fact]
    public void Load_AutoShadedCell_KeepsTheTable()
    {
        var elements = LoadBody(body =>
        {
            body.Append(new Table(
                new TableGrid(new GridColumn { Width = "8568" }),
                new TableRow(
                    new TableCell(
                        new TableCellProperties(new Shading { Color = "auto", Fill = "auto" }),
                        new Paragraph(new Run(new Text("boxed")))))));
        });

        var table = Assert.Single(elements.OfType<WordTable>());
        Assert.Single(table.Rows);
        Assert.Equal("boxed", table.Rows[0].Cells[0].Text);
    }
}