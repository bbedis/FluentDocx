using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

public class ParagraphFormattingTests
{
    private static byte[] Render(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(doc, ms);
        return ms.ToArray();
    }

    private static byte[] ExportPdf(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Pdf().Export(doc, ms);
        return ms.ToArray();
    }

    [Fact]
    public void RoundTrip_ParagraphMarkFace_RoundTrips()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p =>
        {
            p.MarkFontName = "Trebuchet MS";
            p.MarkFontSizePt = 12;
        });

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var mark = Assert.Single(
            d.MainDocumentPart!.Document!.Body!.Descendants<ParagraphMarkRunProperties>());
        Assert.Equal("Trebuchet MS", (string?)mark.GetFirstChild<RunFonts>()!.Ascii);
        Assert.Equal("24", (string?)mark.GetFirstChild<FontSize>()!.Val);

        using var back = WordDocument.Load(new MemoryStream(bytes));
        var paragraph = Assert.IsType<WordParagraph>(back.Elements[0]);
        Assert.Equal("Trebuchet MS", paragraph.MarkFontName);
        Assert.Equal(12, paragraph.MarkFontSizePt);
    }

    [Fact]
    public void RoundTrip_TextPathParagraphFontSize_EmitsFontSize()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.FontSize = 14; });

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var sizes = d.MainDocumentPart!.Document!.Body!.Descendants<FontSize>().Select(f => (string?)f.Val).ToList();
        Assert.Contains("28", sizes); // 14pt → 28 half-points
    }

    [Fact]
    public void RoundTrip_TextPathParagraphColor_EmitsColor()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Color = WordColor.Blue; });

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var colors = d.MainDocumentPart!.Document!.Body!
            .Descendants<DocumentFormat.OpenXml.Wordprocessing.Color>()
            .Select(c => (string?)c.Val).ToList();
        Assert.Contains(WordColor.Blue.Hex, colors);
    }

    [Fact]
    public void RoundTrip_BuilderPathParagraphColor_EmitsColor()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Text("colored"));
        doc.Elements.OfType<WordParagraph>().Single().Color = WordColor.Red;

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var colors = d.MainDocumentPart!.Document!.Body!
            .Descendants<DocumentFormat.OpenXml.Wordprocessing.Color>()
            .Select(c => (string?)c.Val).ToList();
        Assert.Contains(WordColor.Red.Hex, colors);
    }

    [Fact]
    public void Pdf_MultiRunParagraph_CenterAndRightAlignment()
    {
        var center = WordDocument.Create().AddParagraph(r => r.Text("a").Bold().Text("b"));
        center.Elements.OfType<WordParagraph>().Single().Alignment = WordAlignment.Center;

        var right = WordDocument.Create().AddParagraph(r => r.Text("c").Italic().Text("d"));
        right.Elements.OfType<WordParagraph>().Single().Alignment = WordAlignment.Right;

        foreach (var doc in new[] { center, right })
        {
            var bytes = ExportPdf(doc);
            Assert.NotEmpty(bytes);
            Assert.Equal((byte)0x25, bytes[0]);
        }
    }

    [Fact]
    public void Pdf_HeadingParagraphWithRunColor_Renders()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Text("Heading").Color(WordColor.Red));
        doc.Elements.OfType<WordParagraph>().Single().HeadingLevel = 1;

        var bytes = ExportPdf(doc);
        Assert.NotEmpty(bytes);
        Assert.Equal((byte)0x25, bytes[0]);
    }

    #region Paragraph formatting reaches the run

    /// <summary>
    /// A paragraph built the direct way — not through <c>AddParagraph(p =&gt; …)</c> — must
    /// keep its formatting. This is the path a layout renderer uses, and it is the one that
    /// used to lose everything: the serializer decided which layer applied by asking whether
    /// any run carried text, which is true of every paragraph constructed with text.
    /// </summary>
    [Fact]
    public void RoundTrip_DirectlyConstructedParagraph_ParagraphFormattingReachesTheDocx()
    {
        var doc = WordDocument.Create();
        doc.AddElements(
        [
            new WordParagraph("Benjamin Leroy")
            {
                Bold = true,
                Italic = true,
                FontSize = 28,
                FontName = "Inter",
                Color = WordColor.Blue,
            },
        ]);

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var body = d.MainDocumentPart!.Document!.Body!;

        Assert.NotEmpty(body.Descendants<Bold>());
        Assert.NotEmpty(body.Descendants<Italic>());
        Assert.Contains("56", body.Descendants<FontSize>().Select(f => (string?)f.Val)); // 28pt
        Assert.Contains("Inter", body.Descendants<RunFonts>().Select(f => (string?)f.Ascii));
        Assert.Contains(WordColor.Blue.Hex,
            body.Descendants<DocumentFormat.OpenXml.Wordprocessing.Color>().Select(c => (string?)c.Val));
    }

    [Fact]
    public void RoundTrip_RunFormatting_RefinesTheParagraphs()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Text("span").FontSize(20));
        doc.Elements.OfType<WordParagraph>().Single().FontSize = 40;

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var sizes = d.MainDocumentPart!.Document!.Body!.Descendants<FontSize>().Select(f => (string?)f.Val).ToList();

        // The run said 20pt and the paragraph said 40pt. The run is the more specific answer.
        Assert.Contains("40", sizes);
        Assert.DoesNotContain("80", sizes);
    }

    [Fact]
    public void RoundTrip_UnformattedRun_DoesNotShadowTheParagraphsWeight()
    {
        // The run must not claim "not bold" when it was never told; otherwise the paragraph
        // can never supply the answer.
        var doc = WordDocument.Create();
        doc.AddElements([new WordParagraph("bold") { Bold = true }]);

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        Assert.NotEmpty(d.MainDocumentPart!.Document!.Body!.Descendants<Bold>());
    }

    [Fact]
    public void Pdf_DirectlyConstructedParagraph_UsesTheParagraphsFontSize()
    {
        var doc = WordDocument.Create();
        doc.AddElements([new WordParagraph("Large") { FontSize = 30 }]);

        // QuestPDF writes the resolved size into the content stream as a Tf operand. Before
        // the fix every run in this document rendered at the page default of 12.
        Assert.Contains("30 Tf", PdfContent(ExportPdf(doc)));
    }

    /// <summary>Inflates every deflate stream in a PDF and returns their text.</summary>
    private static string PdfContent(byte[] pdf)
    {
        var regex = new System.Text.RegularExpressions.Regex(
            @"stream\r?\n(.*?)endstream", System.Text.RegularExpressions.RegexOptions.Singleline);
        var builder = new System.Text.StringBuilder();

        // Latin1 round-trips bytes losslessly, so the streams can be found by text.
        var raw = System.Text.Encoding.Latin1.GetString(pdf);

        foreach (System.Text.RegularExpressions.Match match in regex.Matches(raw))
        {
            var compressed = System.Text.Encoding.Latin1.GetBytes(match.Groups[1].Value);

            try
            {
                // A PDF /FlateDecode stream is zlib-wrapped — a 2-byte header and a 4-byte
                // checksum — which DeflateStream does not expect. Skip both.
                if (compressed.Length <= 6)
                    continue;

                using var input = new System.IO.MemoryStream(compressed, 2, compressed.Length - 6);
                using var deflate = new System.IO.Compression.DeflateStream(
                    input, System.IO.Compression.CompressionMode.Decompress);
                using var output = new System.IO.MemoryStream();
                deflate.CopyTo(output);
                builder.Append(System.Text.Encoding.Latin1.GetString(output.ToArray()));
            }
            catch (System.IO.InvalidDataException)
            {
                // Not a deflate stream; nothing to read from it.
            }
        }

        return builder.ToString();
    }

    #endregion
}