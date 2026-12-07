using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

public class NestedCellTests
{
    private static readonly byte[] MinimalPng = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVQI12NgAAIABQAB" +
        "Nl7BcQAAAABJRU5ErkJggg==");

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

    // A paragraph with run-level formatting (italic / size / font / color),
    // built through the public builder API.
    private static WordParagraph FormattedParagraph() =>
        WordDocument.Create()
            .AddParagraph(r => r.Text("fmt").Italic().FontSize(11).FontName("Lato").Color(WordColor.Red))
            .Elements.OfType<WordParagraph>().Single();

    private static WordParagraph SpacedParagraph() =>
        WordDocument.Create()
            .AddParagraph(p => { p.Text = "spaced"; p.SpacingBefore = 6; p.SpacingAfter = 3; })
            .Elements.OfType<WordParagraph>().Single();

    [Fact]
    public void RoundTrip_NestedCellElements_RenderIntoCell()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow(row =>
        {
            row.AddCell(c =>
            {
                c.Elements.Add(FormattedParagraph());
                c.Elements.Add(SpacedParagraph());
                c.Elements.Add(new WordImage(MinimalPng, "png"));
                c.Elements.Add(new WordTable().AddRow("inner"));
                c.Elements.Add(new WordHyperlink("link", "https://example.com"));
                c.Elements.Add(WordField.Page()); // unsupported in cells → skipped
            });
        }));

        var bytes = Render(doc);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var body = d.MainDocumentPart!.Document!.Body!;

        var outerTable = body.Descendants<Table>().First();
        var cell = outerTable.Descendants<TableCell>().First();
        var texts = cell.Descendants<Text>().Select(t => t.Text).ToList();

        Assert.Contains("fmt", texts);      // formatted nested paragraph
        Assert.Contains("spaced", texts);   // spaced nested paragraph
        Assert.Contains("[Image]", texts);  // image placeholder
        Assert.Contains("link", texts);     // hyperlink rendered as styled paragraph
        Assert.Contains("inner", texts);    // nested table cell text
        // The unsupported element (WordField) contributed nothing.
        Assert.Empty(cell.Descendants<FieldChar>());
    }

    [Fact]
    public void Pdf_NestedCellElements_Render()
    {
        var centered = new WordParagraph("centered") { Alignment = WordAlignment.Center };
        var right = new WordParagraph("right") { Alignment = WordAlignment.Right };
        var multiRun = WordDocument.Create()
            .AddParagraph(r => r.Text("a").Bold().Text("b"))
            .Elements.OfType<WordParagraph>().Single();
        multiRun.Alignment = WordAlignment.Right;
        var multiRunCenter = WordDocument.Create()
            .AddParagraph(r => r.Text("c").Italic().Text("d"))
            .Elements.OfType<WordParagraph>().Single();
        multiRunCenter.Alignment = WordAlignment.Center;

        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow(row =>
        {
            row.AddCell(c => c.Elements.Add(centered));                       // single nested
            row.AddCell(c =>                                             // multiple nested → column
            {
                c.Elements.Add(right);
                c.Elements.Add(multiRun);
                c.Elements.Add(multiRunCenter);
            });
            row.AddCell(c => c.Elements.Add(new WordImage(MinimalPng, "png")));
            row.AddCell(c => c.Elements.Add(new WordImage(MinimalPng, "png").Rotation(90)));
            row.AddCell(c => c.Elements.Add(new WordTable().AddRow("inner")));
            row.AddCell(c => c.Elements.Add(new WordHyperlink("link", "https://example.com")));
        }));

        var bytes = ExportPdf(doc);
        Assert.NotEmpty(bytes);
        Assert.Equal((byte)0x25, bytes[0]); // %PDF magic
    }

    /// <summary>
    /// A paragraph inside a cell carries its alignment. It used to be dropped entirely, so
    /// a right-aligned date put in a cell arrived left-aligned.
    /// </summary>
    [Fact]
    public void RoundTrip_NestedCellParagraphAlignment_EmitsJustification()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow(row => row.AddCell(c =>
            c.Elements.Add(new WordParagraph("2010 – 2012") { Alignment = WordAlignment.Right }))));

        using var package = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var cell = package.MainDocumentPart!.Document!.Body!
            .Descendants<TableCell>().Single();

        var justification = cell.Descendants<Paragraph>().Single()
            .ParagraphProperties!.Justification!;

        Assert.Equal(JustificationValues.Right, (JustificationValues)justification.Val!);
    }

    /// <summary>
    /// Spacing inside a cell is measured in twips, the unit the body uses. It used to be
    /// written in hundredths of a line — a different unit for the same property.
    /// </summary>
    [Fact]
    public void RoundTrip_NestedCellParagraphSpacing_EmitsTwips()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow(row => row.AddCell(c =>
            c.Elements.Add(new WordParagraph("spaced") { SpacingBefore = 6, SpacingAfter = 3 }))));

        using var package = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var spacing = package.MainDocumentPart!.Document!.Body!
            .Descendants<SpacingBetweenLines>().Single();

        Assert.Equal("120", spacing.Before!.Value);
        Assert.Equal("60", spacing.After!.Value);
    }
}