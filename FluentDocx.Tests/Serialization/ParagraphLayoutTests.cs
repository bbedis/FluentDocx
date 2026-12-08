using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// D3.2 — paragraph formatting: line spacing, indentation, tab stops and
/// keep-with-next / widow control. Properties are asserted against the emitted
/// XML <em>in sequence position</em>, not merely for presence, and each
/// round-trips through <c>Load</c>.
/// </summary>
public class ParagraphLayoutTests
{
    private static byte[] Render(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(doc, ms);
        return ms.ToArray();
    }

    /// <summary>A fully laid-out paragraph: every D3.2 property set at once.</summary>
    private static WordDocument FullyLaidOut()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p =>
        {
            p.Text = "laid out";
            p.StyleName = "MyStyle";
            p.KeepWithNext = true;
            p.KeepLines = true;
            p.WidowControl = true;
            p.TabStops.Add(new WordTabStop(200, WordTabAlignment.Right));
            p.LineSpacing = 1.5;
            p.SpacingBefore = 6;
            p.SpacingAfter = 3;
            p.LeftIndent = 36;
            p.HangingIndent = 18;
            p.Alignment = WordAlignment.Center;
        });
        return doc;
    }

    #region Line spacing

    [Fact]
    public void LineSpacing_EmitsWLineWithAutoRule()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Text = "x"; p.LineSpacing = 1.5; });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var spacing = d.MainDocumentPart!.Document!.Body!
            .Descendants<SpacingBetweenLines>().Single();

        // 1.5 × single spacing is 360 in 240ths of a line, under the auto rule.
        Assert.Equal("360", spacing.Line?.Value);
        Assert.Equal("auto", spacing.LineRule?.ToString());
    }

    [Fact]
    public void LineSpacing_SharesOneWSpacingWithBeforeAndAfter()
    {
        // CT_PPr allows one w:spacing — line, before and after live in it together.
        var doc = WordDocument.Create();
        doc.AddParagraph(p =>
        {
            p.Text = "x";
            p.LineSpacing = 2;
            p.SpacingBefore = 6;
            p.SpacingAfter = 3;
        });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var spacing = d.MainDocumentPart!.Document!.Body!
            .Descendants<SpacingBetweenLines>().Single();

        Assert.Equal("120", spacing.Before?.Value); // 6 pt → 120 twips
        Assert.Equal("60", spacing.After?.Value);   // 3 pt → 60 twips
        Assert.Equal("480", spacing.Line?.Value);   // 2 × 240
    }

    #endregion

    #region Indentation

    [Fact]
    public void LeftIndent_EmitsWInd()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Text = "x"; p.LeftIndent = 36; });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var ind = d.MainDocumentPart!.Document!.Body!.Descendants<Indentation>().Single();

        Assert.Equal("720", ind.Left?.Value); // 36 pt → 720 twips
        Assert.Null(ind.FirstLine?.Value);
        Assert.Null(ind.Hanging?.Value);
    }

    [Fact]
    public void FirstLineIndent_AndHangingIndent_AreCounterparts()
    {
        // Setting one clears the other — OOXML's w:ind carries one or the other.
        var paragraph = new WordParagraph("x");
        paragraph.FirstLineIndent = 10;
        paragraph.HangingIndent = 20;
        Assert.Null(paragraph.FirstLineIndent);
        Assert.Equal(20, paragraph.HangingIndent);

        paragraph.FirstLineIndent = 10;
        Assert.Null(paragraph.HangingIndent);
    }

    [Fact]
    public void HangingIndent_EmitsWHanging()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Text = "x"; p.LeftIndent = 36; p.HangingIndent = 18; });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var ind = d.MainDocumentPart!.Document!.Body!.Descendants<Indentation>().Single();

        Assert.Equal("720", ind.Left?.Value);
        Assert.Equal("360", ind.Hanging?.Value); // 18 pt → 360 twips
        Assert.Null(ind.FirstLine?.Value);
    }

    [Fact]
    public void FirstLineIndent_EmitsWFirstLine()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Text = "x"; p.FirstLineIndent = 10; });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var ind = d.MainDocumentPart!.Document!.Body!.Descendants<Indentation>().Single();

        Assert.Equal("200", ind.FirstLine?.Value); // 10 pt → 200 twips
    }

    #endregion

    #region Tab stops

    [Fact]
    public void TabStops_EmitWTabsWithPositionAndAlignment()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p =>
        {
            p.Text = "date\tvalue";
            p.TabStops.Add(new WordTabStop(200, WordTabAlignment.Right));
            p.TabStops.Add(new WordTabStop(100, WordTabAlignment.Center));
        });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var stops = d.MainDocumentPart!.Document!.Body!
            .Descendants<TabStop>().ToList();

        Assert.Equal(2, stops.Count);
        Assert.Equal("right", stops[0].Val?.ToString());
        Assert.Equal(4000, stops[0].Position?.Value); // 200 pt → 4000 twips
        Assert.Equal("center", stops[1].Val?.ToString());
        Assert.Equal(2000, stops[1].Position?.Value);
    }

    [Fact]
    public void LiteralTab_InRunText_EmitsWTabBetweenTextSegments()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("before\tafter");

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var run = d.MainDocumentPart!.Document!.Body!.Descendants<Run>().First();
        var children = run.ChildElements.Select(e => e.LocalName).ToList();

        Assert.Equal(["t", "tab", "t"], children);
    }

    #endregion

    #region Keep flags

    [Fact]
    public void KeepFlags_EmitTheirElements()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p =>
        {
            p.Text = "x";
            p.KeepWithNext = true;
            p.KeepLines = true;
            p.WidowControl = true;
        });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var pPr = d.MainDocumentPart!.Document!.Body!
            .Descendants<Paragraph>().First().ParagraphProperties!;

        Assert.NotNull(pPr.KeepNext);
        Assert.NotNull(pPr.KeepLines);
        Assert.NotNull(pPr.WidowControl);
    }

    [Fact]
    public void UnsetKeepFlags_EmitNothing()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("plain");

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var pPr = d.MainDocumentPart!.Document!.Body!
            .Descendants<Paragraph>().First().ParagraphProperties!;

        Assert.Null(pPr.KeepNext);
        Assert.Null(pPr.KeepLines);
        Assert.Null(pPr.WidowControl);
    }

    #endregion

    #region Sequence position

    [Fact]
    public void ParagraphProperties_AreEmittedInCT_PPrOrder()
    {
        // CT_PPr is a sequence; presence-only tests could not see an out-of-order child.
        var doc = FullyLaidOut();

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var pPr = d.MainDocumentPart!.Document!.Body!
            .Descendants<Paragraph>().First().ParagraphProperties!;

        var order = pPr.ChildElements.Select(e => e.LocalName).ToList();
        Assert.Equal(
            ["pStyle", "keepNext", "keepLines", "widowControl", "tabs", "spacing", "ind", "jc"],
            order);
    }

    [Fact]
    public void FullyLaidOutParagraph_IsSchemaValid()
    {
        var doc = FullyLaidOut();
        doc.AddTable(t => t.AddRow(r => r.AddCell(c =>
        {
            c.Elements.Add(new WordParagraph("cell") { LineSpacing = 1.15, KeepWithNext = true });
        })));
        doc.AddBullet("bullet");

        using var ms = new MemoryStream(Render(doc));
        using var word = WordprocessingDocument.Open(ms, false);
        var errors = new OpenXmlValidator().Validate(word.MainDocumentPart!).Select(e => e.Description).ToList();

        Assert.Empty(errors);
    }

    #endregion

    #region The cell path shares the paragraph path

    [Fact]
    public void CellParagraph_CarriesTheSameLayoutProperties()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow(r => r.AddCell(c =>
        {
            c.Elements.Add(new WordParagraph("dated")
            {
                TabStops = { new WordTabStop(200, WordTabAlignment.Right) },
                LineSpacing = 1.5,
                LeftIndent = 10,
            });
        })));

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var cell = d.MainDocumentPart!.Document!.Body!.Descendants<TableCell>().First();

        Assert.NotNull(cell.Descendants<Tabs>().Single());
        Assert.NotNull(cell.Descendants<SpacingBetweenLines>().Single());
        Assert.NotNull(cell.Descendants<Indentation>().Single());
    }

    #endregion

    #region Round-trip

    [Fact]
    public void RoundTrip_LayoutProperties_ReadBackThroughLoad()
    {
        var doc = FullyLaidOut();

        using var source = new MemoryStream(Render(doc));
        var loaded = WordDocument.Load(source);
        var paragraph = loaded.Elements.OfType<WordParagraph>().Single();

        Assert.Equal(1.5, paragraph.LineSpacing);
        Assert.Equal(36, paragraph.LeftIndent);
        Assert.Null(paragraph.FirstLineIndent);
        Assert.Equal(18, paragraph.HangingIndent);
        Assert.True(paragraph.KeepWithNext);
        Assert.True(paragraph.KeepLines);
        Assert.True(paragraph.WidowControl);

        var stop = Assert.Single(paragraph.TabStops);
        Assert.Equal(200, stop.Position);
        Assert.Equal(WordTabAlignment.Right, stop.Alignment);
    }

    [Fact]
    public void RoundTrip_TabText_ReadBackAsLiteralTabs()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("before\tafter");

        using var source = new MemoryStream(Render(doc));
        var loaded = WordDocument.Load(source);

        Assert.Equal("before\tafter", loaded.Elements.OfType<WordParagraph>().Single().FullText);
    }

    [Fact]
    public void RoundTrip_FirstLineIndent_ReadBackAsFirstLine()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Text = "x"; p.FirstLineIndent = 10; });

        using var source = new MemoryStream(Render(doc));
        var loaded = WordDocument.Load(source);

        Assert.Equal(10, loaded.Elements.OfType<WordParagraph>().Single().FirstLineIndent);
    }

    [Fact]
    public void Clone_CarriesLayoutProperties()
    {
        var doc = FullyLaidOut();

        var clones = doc.CloneElements(doc.Elements);
        var clonedDoc = WordDocument.Create();
        clonedDoc.AddElements(clones);

        var paragraph = clonedDoc.Elements.OfType<WordParagraph>().Single();
        Assert.Equal(1.5, paragraph.LineSpacing);
        Assert.Equal(36, paragraph.LeftIndent);
        Assert.Equal(18, paragraph.HangingIndent);
        Assert.True(paragraph.KeepWithNext);
        Assert.Equal(WordTabAlignment.Right, Assert.Single(paragraph.TabStops).Alignment);
    }

    #endregion

    #region The list path still indents

    [Fact]
    public void ListItem_StillEmitsItsIndentation()
    {
        var doc = WordDocument.Create();
        doc.AddBullet("item");

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var ind = d.MainDocumentPart!.Document!.Body!
            .Descendants<Indentation>().Single();

        // 360 twips left, 360 hanging — the bullet sits at the line start and
        // the text (and every wrapped line) lands at 360, matching Word's own
        // List Bullet definition instead of indenting the glyph further.
        Assert.Equal("360", ind.Left?.Value);
        Assert.Equal("360", ind.Hanging?.Value);
        Assert.Null(ind.FirstLine);
    }

    #endregion
}