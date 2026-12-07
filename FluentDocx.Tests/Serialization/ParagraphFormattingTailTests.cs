using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// D4.2 — paragraph formatting additions: right indent, page-break-before and
/// the line-spacing rule. Each property is asserted against the emitted XML in
/// sequence position, and each round-trips through <c>Load</c>.
/// </summary>
public class ParagraphFormattingTailTests
{
    private static byte[] Render(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(doc, ms);
        return ms.ToArray();
    }

    #region Right indent

    [Fact]
    public void RightIndent_EmitsWIndRight()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Text = "x"; p.RightIndent = 24; });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var ind = d.MainDocumentPart!.Document!.Body!.Descendants<Indentation>().Single();

        Assert.Equal("480", ind.Right?.Value); // 24 pt → 480 twips
        Assert.Null(ind.Left?.Value);
    }

    [Fact]
    public void RightIndent_IsIndependentOfLeftIndent()
    {
        // Unlike the first-line / hanging counterparts, both sides can be stated.
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Text = "x"; p.LeftIndent = 36; p.RightIndent = 24; });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var ind = d.MainDocumentPart!.Document!.Body!.Descendants<Indentation>().Single();

        Assert.Equal("720", ind.Left?.Value);
        Assert.Equal("480", ind.Right?.Value);
    }

    #endregion

    #region Page break before

    [Fact]
    public void PageBreakBefore_EmitsItsElement()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Text = "x"; p.PageBreakBefore = true; });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var pPr = d.MainDocumentPart!.Document!.Body!
            .Descendants<Paragraph>().First().ParagraphProperties!;

        Assert.NotNull(pPr.GetFirstChild<PageBreakBefore>());
    }

    [Fact]
    public void PageBreakBefore_SitsBetweenKeepLinesAndWidowControl()
    {
        // CT_PPrBase places pageBreakBefore between keepLines and widowControl.
        var doc = WordDocument.Create();
        doc.AddParagraph(p =>
        {
            p.Text = "x";
            p.KeepWithNext = true;
            p.KeepLines = true;
            p.PageBreakBefore = true;
            p.WidowControl = true;
        });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var pPr = d.MainDocumentPart!.Document!.Body!
            .Descendants<Paragraph>().First().ParagraphProperties!;

        var order = pPr.ChildElements.Select(e => e.LocalName).ToList();
        Assert.Equal(["keepNext", "keepLines", "pageBreakBefore", "widowControl"], order);
    }

    #endregion

    #region Line spacing rule

    [Fact]
    public void LineSpacingRule_Multiple_EmitsAutoWith240ths()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Text = "x"; p.LineSpacing = 1.5; p.LineSpacingRule = WordLineSpacingRule.Multiple; });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var spacing = d.MainDocumentPart!.Document!.Body!
            .Descendants<SpacingBetweenLines>().Single();

        Assert.Equal("360", spacing.Line?.Value);
        Assert.Equal("auto", spacing.LineRule?.ToString());
    }

    [Fact]
    public void LineSpacingRule_Single_Emits240Auto()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Text = "x"; p.LineSpacingRule = WordLineSpacingRule.Single; });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var spacing = d.MainDocumentPart!.Document!.Body!
            .Descendants<SpacingBetweenLines>().Single();

        Assert.Equal("240", spacing.Line?.Value);
        Assert.Equal("auto", spacing.LineRule?.ToString());
    }

    [Fact]
    public void LineSpacingRule_Exactly_EmitsTwipsExact()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Text = "x"; p.LineSpacing = 18; p.LineSpacingRule = WordLineSpacingRule.Exactly; });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var spacing = d.MainDocumentPart!.Document!.Body!
            .Descendants<SpacingBetweenLines>().Single();

        // 18 pt → 360 twips, under the exact rule.
        Assert.Equal("360", spacing.Line?.Value);
        Assert.Equal("exact", spacing.LineRule?.ToString());
    }

    [Fact]
    public void LineSpacingRule_AtLeast_EmitsTwipsAtLeast()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Text = "x"; p.LineSpacing = 18; p.LineSpacingRule = WordLineSpacingRule.AtLeast; });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var spacing = d.MainDocumentPart!.Document!.Body!
            .Descendants<SpacingBetweenLines>().Single();

        Assert.Equal("360", spacing.Line?.Value);
        Assert.Equal("atLeast", spacing.LineRule?.ToString());
    }

    [Fact]
    public void NoLineSpacingRule_KeepsTheMultipleReading()
    {
        // D3.2 shipped the multiple rule as the default; it must not regress.
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Text = "x"; p.LineSpacing = 2; });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var spacing = d.MainDocumentPart!.Document!.Body!
            .Descendants<SpacingBetweenLines>().Single();

        Assert.Equal("480", spacing.Line?.Value);
        Assert.Equal("auto", spacing.LineRule?.ToString());
    }

    [Fact]
    public void BeforeAfterOnly_DoesNotEmitALine()
    {
        // Stating only before/after must not invent a line value.
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Text = "x"; p.SpacingBefore = 6; });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var spacing = d.MainDocumentPart!.Document!.Body!
            .Descendants<SpacingBetweenLines>().Single();

        Assert.Null(spacing.Line?.Value);
        Assert.Null(spacing.LineRule?.Value);
    }

    #endregion

    #region Sequence and schema

    [Fact]
    public void FullyStyledParagraph_IsSchemaValid()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p =>
        {
            p.Text = "x";
            p.StyleName = "MyStyle";
            p.KeepWithNext = true;
            p.KeepLines = true;
            p.PageBreakBefore = true;
            p.WidowControl = true;
            p.TabStops.Add(new WordTabStop(200, WordTabAlignment.Right));
            p.LineSpacing = 18;
            p.LineSpacingRule = WordLineSpacingRule.Exactly;
            p.SpacingBefore = 6;
            p.LeftIndent = 36;
            p.RightIndent = 24;
            p.Alignment = WordAlignment.Center;
        });

        using var ms = new MemoryStream(Render(doc));
        using var word = WordprocessingDocument.Open(ms, false);
        var errors = new OpenXmlValidator().Validate(word.MainDocumentPart!).Select(e => e.Description).ToList();

        Assert.Empty(errors);
    }

    #endregion

    #region Round-trip

    [Fact]
    public void RoundTrip_RightIndentAndPageBreak_ReadBackThroughLoad()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Text = "x"; p.RightIndent = 24; p.PageBreakBefore = true; });

        using var source = new MemoryStream(Render(doc));
        var loaded = WordDocument.Load(source);
        var paragraph = loaded.Elements.OfType<WordParagraph>().Single();

        Assert.Equal(24, paragraph.RightIndent);
        Assert.True(paragraph.PageBreakBefore);
    }

    [Fact]
    public void RoundTrip_ExactlyAndAtLeast_RulesReadBack()
    {
        foreach (var rule in new[] { WordLineSpacingRule.Exactly, WordLineSpacingRule.AtLeast })
        {
            var doc = WordDocument.Create();
            doc.AddParagraph(p => { p.Text = "x"; p.LineSpacing = 18; p.LineSpacingRule = rule; });

            using var source = new MemoryStream(Render(doc));
            var paragraph = WordDocument.Load(source).Elements.OfType<WordParagraph>().Single();

            Assert.Equal(rule, paragraph.LineSpacingRule);
            Assert.Equal(18, paragraph.LineSpacing);
        }
    }

    [Fact]
    public void RoundTrip_SingleAndMultiple_CanonicaliseToTheAutoReading()
    {
        // Single and Multiple both serialise to line=240-or-240×n under auto, so
        // the loader cannot tell them apart — it reads back the multiple value
        // with no explicit rule. The XML is identical; the test states that
        // rather than hiding it.
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Text = "x"; p.LineSpacingRule = WordLineSpacingRule.Single; });

        using var source = new MemoryStream(Render(doc));
        var paragraph = WordDocument.Load(source).Elements.OfType<WordParagraph>().Single();

        Assert.Equal(1.0, paragraph.LineSpacing);
        Assert.Null(paragraph.LineSpacingRule);
    }

    [Fact]
    public void Clone_CarriesTheNewParagraphProperties()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p =>
        {
            p.Text = "x";
            p.RightIndent = 24;
            p.PageBreakBefore = true;
            p.LineSpacing = 18;
            p.LineSpacingRule = WordLineSpacingRule.Exactly;
        });

        var clones = doc.CloneElements(doc.Elements);
        var clonedDoc = WordDocument.Create();
        clonedDoc.AddElements(clones);

        var paragraph = clonedDoc.Elements.OfType<WordParagraph>().Single();
        Assert.Equal(24, paragraph.RightIndent);
        Assert.True(paragraph.PageBreakBefore);
        Assert.Equal(WordLineSpacingRule.Exactly, paragraph.LineSpacingRule);
    }

    #endregion
}