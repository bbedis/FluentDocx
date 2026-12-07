using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// D3.1 — run decorations: underline, strike, sub/superscript, highlight and
/// character spacing. Each property is asserted against the emitted OOXML, the
/// schema order of <c>CT_RPr</c>, and the <c>Load</c> round-trip.
/// </summary>
public class RunDecorationTests
{
    private static byte[] Render(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(doc, ms);
        return ms.ToArray();
    }

    /// <summary>The <c>w:rPr</c> of the first run in the document's body.</summary>
    private static RunProperties FirstRunProperties(WordDocument doc)
    {
        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        return d.MainDocumentPart!.Document!.Body!
            .Descendants<Run>()
            .First()
            .RunProperties!;
    }

    #region The builder path

    [Fact]
    public void Builder_Underline_EmitsWU()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Underline().Text("underlined"));

        var rPr = FirstRunProperties(doc);
        Assert.NotNull(rPr.Underline);
        Assert.Equal("single", rPr.Underline!.Val?.ToString());
    }

    [Fact]
    public void Builder_Strike_EmitsWStrike()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Strike().Text("struck"));

        Assert.NotNull(FirstRunProperties(doc).Strike);
    }

    [Fact]
    public void Builder_Subscript_EmitsWVertAlignSubscript()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Subscript().Text("2"));

        var rPr = FirstRunProperties(doc);
        Assert.Equal("subscript", rPr.VerticalTextAlignment?.Val?.ToString());
    }

    [Fact]
    public void Builder_Superscript_EmitsWVertAlignSuperscript()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Superscript().Text("2"));

        var rPr = FirstRunProperties(doc);
        Assert.Equal("superscript", rPr.VerticalTextAlignment?.Val?.ToString());
    }

    [Fact]
    public void Builder_Highlight_EmitsWHighlight()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Highlight(WordHighlight.Yellow).Text("noted"));

        var rPr = FirstRunProperties(doc);
        Assert.Equal("yellow", rPr.Highlight?.Val?.ToString());
    }

    [Fact]
    public void Builder_CharacterSpacing_EmitsWSpacingInRTwips()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.CharacterSpacing(1.5).Text("tracked"));

        // 1.5 pt → 30 twips, the unit rPr w:spacing carries.
        var rPr = FirstRunProperties(doc);
        Assert.Equal(30, rPr.Spacing?.Val?.Value);
    }

    [Theory]
    [InlineData(WordHighlight.Black, "black")]
    [InlineData(WordHighlight.Blue, "blue")]
    [InlineData(WordHighlight.Cyan, "cyan")]
    [InlineData(WordHighlight.DarkBlue, "darkBlue")]
    [InlineData(WordHighlight.DarkCyan, "darkCyan")]
    [InlineData(WordHighlight.DarkGreen, "darkGreen")]
    [InlineData(WordHighlight.DarkMagenta, "darkMagenta")]
    [InlineData(WordHighlight.DarkRed, "darkRed")]
    [InlineData(WordHighlight.DarkYellow, "darkYellow")]
    [InlineData(WordHighlight.Green, "green")]
    [InlineData(WordHighlight.LightGray, "lightGray")]
    [InlineData(WordHighlight.Magenta, "magenta")]
    [InlineData(WordHighlight.Red, "red")]
    [InlineData(WordHighlight.White, "white")]
    [InlineData(WordHighlight.Yellow, "yellow")]
    public void Builder_EveryHighlight_EmitsItsOoxmlName(WordHighlight highlight, string expected)
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Highlight(highlight).Text("x"));

        Assert.Equal(expected, FirstRunProperties(doc).Highlight?.Val?.ToString());

        // The same value must read back through Load — both directions of the map.
        using var source = new MemoryStream(Render(doc));
        var loaded = WordDocument.Load(source);
        Assert.Equal(highlight, loaded.Elements.OfType<WordParagraph>().Single().Highlight);
    }

    [Fact]
    public void NormalVerticalText_EmitsNoVertAlign()
    {
        // Normal is the absence of a position, not a value to write.
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Text = "x"; p.VerticalText = WordVerticalTextAlignment.Normal; });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var run = d.MainDocumentPart!.Document!.Body!.Descendants<Run>().First();

        // The run states nothing else, so it carries no w:rPr at all — let alone a w:vertAlign.
        Assert.Null(run.RunProperties?.VerticalTextAlignment);
    }

    #endregion

    #region The flat path

    [Fact]
    public void FlatPath_Decorations_EmitTheSameElements()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p =>
        {
            p.Text = "decorated";
            p.Underline = true;
            p.Strike = true;
            p.VerticalText = WordVerticalTextAlignment.Superscript;
            p.Highlight = WordHighlight.Cyan;
            p.CharacterSpacing = 2;
        });

        var rPr = FirstRunProperties(doc);
        Assert.NotNull(rPr.Underline);
        Assert.NotNull(rPr.Strike);
        Assert.Equal("superscript", rPr.VerticalTextAlignment?.Val?.ToString());
        Assert.Equal("cyan", rPr.Highlight?.Val?.ToString());
        Assert.Equal(40, rPr.Spacing?.Val?.Value); // 2 pt → 40 twips
    }

    [Fact]
    public void ParagraphDecoration_ReachesTheRunWhenTheRunDidNotSay()
    {
        // The paragraph is the baseline: a run that states nothing takes the
        // paragraph's answer, for every decoration, not just weight.
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Text("baseline"));
        doc.Elements.OfType<WordParagraph>().Single().Underline = true;

        var rPr = FirstRunProperties(doc);
        Assert.NotNull(rPr.Underline);
    }

    [Fact]
    public void RunDecoration_DoesNotClaimOffWhenItWasNeverTold()
    {
        // A run the builder never decorated must not shadow the paragraph —
        // "unset" is not "off".
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Bold().Text("a").Text("b"));
        var paragraph = doc.Elements.OfType<WordParagraph>().Single();
        paragraph.Underline = true;
        paragraph.Highlight = WordHighlight.Yellow;

        var rPr = FirstRunProperties(doc);
        Assert.NotNull(rPr.Underline);
        Assert.Equal("yellow", rPr.Highlight?.Val?.ToString());
    }

    #endregion

    #region Schema order and validation

    [Fact]
    public void RunProperties_AreEmittedInCT_RPrOrder()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r
            .FontName("Calibri")
            .Bold()
            .Italic()
            .Strike()
            .Color(WordColor.Red)
            .CharacterSpacing(1)
            .FontSize(12)
            .Highlight(WordHighlight.Green)
            .Underline()
            .Superscript()
            .Text("all"));

        var rPr = FirstRunProperties(doc);
        var order = rPr.ChildElements.Select(e => e.LocalName).ToList();

        Assert.Equal(
            ["rFonts", "b", "i", "strike", "color", "spacing", "sz", "highlight", "u", "vertAlign"],
            order);
    }

    [Fact]
    public void DecoratedDocument_IsSchemaValid()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r
            .Bold().Underline().Strike().Superscript()
            .Highlight(WordHighlight.Yellow).CharacterSpacing(0.5)
            .Text("decorated"));

        using var ms = new MemoryStream(Render(doc));
        using var word = WordprocessingDocument.Open(ms, false);
        var errors = new OpenXmlValidator().Validate(word.MainDocumentPart!).Select(e => e.Description).ToList();

        Assert.Empty(errors);
    }

    #endregion

    #region Round-trip

    [Fact]
    public void RoundTrip_Decorations_ReadBackThroughLoad()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r
            .Underline().Strike().Subscript()
            .Highlight(WordHighlight.Yellow).CharacterSpacing(1.5)
            .Text("round trip"));

        using var source = new MemoryStream(Render(doc));
        var loaded = WordDocument.Load(source);
        var paragraph = loaded.Elements.OfType<WordParagraph>().Single();

        Assert.True(paragraph.Underline);
        Assert.True(paragraph.Strike);
        Assert.Equal(WordVerticalTextAlignment.Subscript, paragraph.VerticalText);
        Assert.Equal(WordHighlight.Yellow, paragraph.Highlight);
        Assert.Equal(1.5, paragraph.CharacterSpacing);
    }

    [Fact]
    public void RoundTrip_Superscript_ReadBackThroughLoad()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Text = "x2"; p.VerticalText = WordVerticalTextAlignment.Superscript; });

        using var source = new MemoryStream(Render(doc));
        var loaded = WordDocument.Load(source);

        Assert.Equal(
            WordVerticalTextAlignment.Superscript,
            loaded.Elements.OfType<WordParagraph>().Single().VerticalText);
    }

    [Fact]
    public void RoundTrip_UndecoratedParagraph_ReadsBackWithoutDecorations()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("plain");

        using var source = new MemoryStream(Render(doc));
        var loaded = WordDocument.Load(source);
        var paragraph = loaded.Elements.OfType<WordParagraph>().Single();

        Assert.False(paragraph.Underline);
        Assert.False(paragraph.Strike);
        Assert.Null(paragraph.VerticalText);
        Assert.Null(paragraph.Highlight);
        Assert.Null(paragraph.CharacterSpacing);
    }

    #endregion

    #region Element-level paths

    [Fact]
    public void FromRuns_CarriesDecorations()
    {
        var paragraph = WordParagraph.FromRuns(r => r
            .Underline().Highlight(WordHighlight.Red).CharacterSpacing(3).Text("span"));

        var doc = WordDocument.Create();
        doc.AddElements([paragraph]);

        var rPr = FirstRunProperties(doc);
        Assert.NotNull(rPr.Underline);
        Assert.Equal("red", rPr.Highlight?.Val?.ToString());
        Assert.Equal(60, rPr.Spacing?.Val?.Value);
    }

    [Fact]
    public void Clone_CarriesRunDecorations()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Underline().Strike().Text("cloned"));

        var clones = doc.CloneElements(doc.Elements);
        var clonedDoc = WordDocument.Create();
        clonedDoc.AddElements(clones);

        var rPr = FirstRunProperties(clonedDoc);
        Assert.NotNull(rPr.Underline);
        Assert.NotNull(rPr.Strike);
    }

    [Fact]
    public void Builder_FormattingAfterAnEmptyText_AddsATrailingRun()
    {
        // No run with content exists to attach the pending state to, so the
        // builder adds a trailing empty run carrying it.
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Text(string.Empty).Underline());

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var runs = d.MainDocumentPart!.Document!.Body!.Descendants<Run>().ToList();

        Assert.Contains(runs, r => r.RunProperties?.Underline is not null);
    }

    [Fact]
    public void Builder_NullText_IsTreatedAsEmpty()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Bold().Text(null!));

        Assert.NotNull(FirstRunProperties(doc).Bold);
    }

    #endregion

    #region PDF is unaffected (D3 is .docx-scoped)

    [Fact]
    public void Pdf_DecoratedParagraph_StillExports()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Underline().Strike().Superscript().Text("pdf"));

        using var ms = new MemoryStream();
        EngineOptions.Default.Pdf().Export(doc, ms);

        var bytes = ms.ToArray();
        Assert.NotEmpty(bytes);
        Assert.Equal((byte)0x25, bytes[0]); // %PDF
    }

    #endregion
}