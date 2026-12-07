using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Validates the OOXML this library emits against the ECMA-376 schema.
/// </summary>
/// <remarks>
/// Round-trip and XML-inspection tests cannot catch a malformed document: both the
/// SDK and Word tolerate output the schema rejects, so a wrong element name simply
/// reads back as absent and the tests still pass. The validator is the only check
/// that notices. It caught <c>w:pageSize</c>, which is not an OOXML element at all
/// — the page size and orientation were silently dropped from every document.
/// </remarks>
public class SchemaValidationTests
{
    /// <summary>Serializes <paramref name="doc"/> and returns the schema errors, if any.</summary>
    private static string Validate(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(doc, ms);

        using var word = WordprocessingDocument.Open(new MemoryStream(ms.ToArray()), false);
        return string.Join(
            Environment.NewLine,
            new OpenXmlValidator().Validate(word.MainDocumentPart!).Select(e => e.Description));
    }

    [Fact]
    public void SimpleDocument_IsSchemaValid()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("hello");

        Assert.Empty(Validate(doc));
    }

    [Fact]
    public void LandscapeDocument_IsSchemaValid()
    {
        var doc = WordDocument.Create();
        doc.Landscape().AddParagraph("wide");

        Assert.Empty(Validate(doc));
    }

    [Fact]
    public void DocumentWithHeaderFooterAndSection_IsSchemaValid()
    {
        var doc = WordDocument.Create();
        doc.Header(h => h.Text("top")).Footer(f => f.Text("bottom"));
        doc.AddParagraph("first page");
        doc.AddSection().AddParagraph("second page");

        Assert.Empty(Validate(doc));
    }

    [Fact]
    public void DocumentWithTable_IsSchemaValid()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow(r => r.AddCell("a").AddCell("b")));

        Assert.Empty(Validate(doc));
    }

    [Fact]
    public void DocumentWithFootnoteAndComment_IsSchemaValid()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("text").AddFootnote("a note").AddComment("a comment");

        Assert.Empty(Validate(doc));
    }

    [Fact]
    public void DocumentWithRule_IsSchemaValid()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("above").AddRule(1.5, WordColor.GrayDark).AddParagraph("below");

        Assert.Empty(Validate(doc));
    }

    [Fact]
    public void DocumentWithPerSideTableBorders_IsSchemaValid()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t
            .AddRow("A", "B")
            .Borders(WordBorderSide.Top, WordBorder.Single)
            .Borders(WordBorderSide.Bottom, WordBorder.Double, WordColor.Blue));

        Assert.Empty(Validate(doc));
    }

    /// <summary>
    /// <c>CT_PPr</c> is a sequence: <c>w:spacing</c> precedes <c>w:jc</c> in it.
    /// </summary>
    /// <remarks>
    /// This combination was emitted in the wrong order and the validator accepted the
    /// document only because no earlier test put the two on one paragraph.
    /// </remarks>
    [Fact]
    public void DocumentWithSpacingAndAlignment_IsSchemaValid()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p =>
        {
            p.Text = "spaced and centred";
            p.Alignment = WordAlignment.Center;
            p.SpacingBefore = 12;
            p.SpacingAfter = 6;
        });

        Assert.Empty(Validate(doc));
    }

    /// <summary>
    /// <c>CT_RPr</c> is a sequence: <c>w:rFonts</c>, <c>w:b</c>, <c>w:i</c>, <c>w:color</c>
    /// and <c>w:sz</c> come in that order and no other.
    /// </summary>
    /// <remarks>
    /// Run properties were appended in three different orders, none of them the schema's, so
    /// every styled document the library wrote was one the validator rejects. Word opens it
    /// anyway — which is why no earlier test noticed.
    /// </remarks>
    [Fact]
    public void DocumentWithStyledRuns_IsSchemaValid()
    {
        var doc = WordDocument.Create();

        doc.Style("Accent", s =>
        {
            s.Bold = true;
            s.Italic = true;
            s.FontSize = 12;
            s.FontName = "Arial";
            s.Color = WordColor.Red;
        });

        doc.AddParagraph(r => r
            .FontName("Calibri")
            .Bold()
            .Italic()
            .Color(WordColor.Blue)
            .FontSize(14)
            .Text("styled run"));

        doc.AddParagraph(p =>
        {
            p.Text = "paragraph level";
            p.Bold = true;
            p.Italic = true;
            p.FontSize = 11;
            p.FontName = "Georgia";
            p.Color = WordColor.Gray;
        });

        doc.AddTable(t => t.AddRow(r => r
            .AddCell(c =>
            {
                c.Text = "cell text";
                c.Bold = true;
                c.FontSize = 10;
                c.Color = WordColor.GrayDark;
            })
            .AddCell(c => c.Elements.Add(new WordParagraph("nested")
            {
                Bold = true,
                FontName = "Arial",
                FontSize = 9,
                Color = WordColor.Red,
            }))));

        Assert.Empty(Validate(doc));
    }

    /// <summary>
    /// <c>CT_PPr</c> allows exactly one <c>w:pStyle</c>. A heading level and a named style
    /// both name one, so emitting both produced a document the schema rejects.
    /// </summary>
    [Fact]
    public void DocumentWithHeadingLevelAndStyleName_IsSchemaValid()
    {
        var doc = WordDocument.Create();
        doc.Style("Accent", s => s.Bold = true);
        doc.AddParagraph(p =>
        {
            p.Text = "both";
            p.HeadingLevel = 2;
            p.StyleName = "Accent";
        });

        Assert.Empty(Validate(doc));
    }
}