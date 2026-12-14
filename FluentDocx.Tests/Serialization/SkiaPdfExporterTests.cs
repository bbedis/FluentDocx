using FluentDocx.Model;
using FluentDocx.Serialization;
using UglyToad.PdfPig;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// The Skia exporter's smoke test with teeth: the PDF it writes is opened back with
/// PdfPig — the plan's validation dep, test-only — and the page count, the geometry and
/// the text are read from the file, not assumed from the call.
/// </summary>
public sealed class SkiaPdfExporterTests
{
    private static readonly SkiaPdfExporter Exporter = new();

    private const string OnePixelPng =
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

    private static byte[] Export(WordDocument doc)
    {
        using var stream = new MemoryStream();
        Exporter.Export(doc, stream);
        return stream.ToArray();
    }

    [Fact]
    public void Export_writes_a_pdf_the_reader_can_open()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("Hello world.");

        var bytes = Export(doc);

        Assert.StartsWith("%PDF", System.Text.Encoding.Latin1.GetString(bytes, 0, 4));

        using var pdf = PdfDocument.Open(new MemoryStream(bytes));
        Assert.Equal(1, pdf.NumberOfPages);
    }

    [Fact]
    public void The_text_survives_the_round_trip()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("The quick brown fox.");

        using var pdf = PdfDocument.Open(new MemoryStream(Export(doc)));
        var text = pdf.GetPage(1).Text;

        Assert.Contains("The", text);
        Assert.Contains("quick", text);
        Assert.Contains("fox.", text);
    }

    [Fact]
    public void Content_taller_than_a_page_composes_more_pages()
    {
        var doc = WordDocument.Create();
        for (int i = 0; i < 80; i++)
            doc.AddParagraph($"Line {i} of a long document.");

        using var pdf = PdfDocument.Open(new MemoryStream(Export(doc)));

        Assert.True(pdf.NumberOfPages > 1);
    }

    [Fact]
    public void Landscape_lays_the_page_out_wide()
    {
        var doc = WordDocument.Create();
        doc.Landscape().AddParagraph("Wide.");

        using var pdf = PdfDocument.Open(new MemoryStream(Export(doc)));
        var page = pdf.GetPage(1);

        Assert.True(page.Width > page.Height);
    }

    [Fact]
    public void An_empty_document_is_one_page()
    {
        var doc = WordDocument.Create();

        using var pdf = PdfDocument.Open(new MemoryStream(Export(doc)));

        Assert.Equal(1, pdf.NumberOfPages);
    }

    [Fact]
    public void Header_and_footer_fields_resolve_to_real_numbers()
    {
        var doc = WordDocument.Create();
        doc.Header(h => h.Text("Page ").PageNumber().Text(" of ").TotalPages());
        doc.AddParagraph("Body.");

        using var pdf = PdfDocument.Open(new MemoryStream(Export(doc)));
        var text = pdf.GetPage(1).Text;

        Assert.Contains("Page", text);
        Assert.Contains("of", text);
        // A one-page document: the PAGE field is 1 and NUMPAGES is 1.
        Assert.Contains('1', text);
    }

    [Fact]
    public void Every_element_type_exports_without_throwing()
    {
        var doc = WordDocument.Create();
        doc.AddHeading("Title", 1);
        doc.AddParagraph("Body.");
        doc.AddRule(1.5, WordColor.Blue);
        doc.AddBullet("a bullet");
        doc.AddNumber("a number");
        doc.AddHyperlink("a link", "https://example.com");
        doc.AddImage(Convert.FromBase64String(OnePixelPng), "png", 10, 10);
        doc.AddFootnote("a note");
        doc.AddTable(t => t.AddRow("a", "b"));
        doc.SetWatermark("DRAFT");

        using var pdf = PdfDocument.Open(new MemoryStream(Export(doc)));

        Assert.True(pdf.NumberOfPages >= 1);
    }

    [Fact]
    public void Metadata_carries_the_stated_properties()
    {
        var doc = WordDocument.Create();
        doc.Properties(p =>
        {
            p.Author = "Bacem";
            p.Title = "A title";
            p.Subject = "A subject";
            p.Keywords = "kw1,kw2";
        });
        doc.AddParagraph("Body.");

        using var pdf = PdfDocument.Open(new MemoryStream(Export(doc)));
        var information = pdf.Information;

        Assert.Equal("Bacem", information.Author);
        Assert.Equal("A title", information.Title);
        Assert.Equal("A subject", information.Subject);
        Assert.Equal("kw1,kw2", information.Keywords);
    }

    [Fact]
    public void Properties_the_document_does_not_state_stay_out_of_the_metadata()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("Body.");

        using var pdf = PdfDocument.Open(new MemoryStream(Export(doc)));

        Assert.True(string.IsNullOrEmpty(pdf.Information.Title));
    }

    [Fact]
    public void ACentred_and_right_aligned_header_and_footer_resolve()
    {
        var doc = WordDocument.Create();
        doc.Header(h => h.AlignCenter().Text("Centre ").PageNumber());
        doc.Footer(f => f.AlignRight().Text("Foot ").TotalPages());
        doc.AddParagraph("Body.");

        using var pdf = PdfDocument.Open(new MemoryStream(Export(doc)));
        var text = pdf.GetPage(1).Text;

        Assert.Contains("Centre", text);
        Assert.Contains("Foot", text);
        Assert.Equal(1, pdf.NumberOfPages);
    }

    [Fact]
    public void A_null_document_or_target_is_refused()
    {
        Assert.Throws<ArgumentNullException>(() => Exporter.Export(null!, new MemoryStream()));
        Assert.Throws<ArgumentNullException>(() => Exporter.Export(WordDocument.Create(), null!));
    }

    // --- Ported from the QuestPDF exporter's tests: the end-to-end paths those covered,
    // --- read back with the plan's validation dep instead of raw bytes.

    [Fact]
    public void A_section_break_forces_a_second_page()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("Première");
        doc.AddSection();
        doc.AddParagraph("Deuxième");

        using var pdf = PdfDocument.Open(new MemoryStream(Export(doc)));

        Assert.True(pdf.NumberOfPages >= 2, "AddSection() must start a new page.");
    }

    [Fact]
    public void A_document_of_many_sections_composes_one_page_per_section()
    {
        // Every range's blocks are appended to the ones the flow already holds, so a
        // range handing back the whole accumulated list re-appended the sections above
        // it: two sections came back as two pages by coincidence and five as fifteen.
        var doc = WordDocument.Create();
        for (var i = 0; i < 5; i++)
        {
            doc.AddParagraph($"Section {i}.");
            if (i < 4)
                doc.AddSection();
        }

        using var pdf = PdfDocument.Open(new MemoryStream(Export(doc)));

        Assert.Equal(5, pdf.NumberOfPages);
    }

    [Fact]
    public void AMulti_run_paragraph_renders_in_each_alignment()
    {
        var centered = WordDocument.Create();
        centered.AddParagraph(p =>
        {
            p.Alignment = WordAlignment.Center;
            p.Bold = true;
        });

        var right = WordDocument.Create();
        right.AddParagraph(p =>
        {
            p.Alignment = WordAlignment.Right;
            p.Italic = true;
        });

        using var pdfCenter = PdfDocument.Open(new MemoryStream(Export(centered)));
        using var pdfRight = PdfDocument.Open(new MemoryStream(Export(right)));

        Assert.True(pdfCenter.NumberOfPages >= 1);
        Assert.True(pdfRight.NumberOfPages >= 1);
    }

    [Fact]
    public void A_colored_run_renders()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Color(WordColor.Red).Text("Red Heading"));

        using var pdf = PdfDocument.Open(new MemoryStream(Export(doc)));

        Assert.True(pdf.NumberOfPages >= 1);
    }

    [Fact]
    public void A_shaded_and_thick_bordered_cell_renders()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow(r => r
            .AddCell("A")
            .AddCell(c => { c.Text = "B"; c.ShadeColor = WordColor.FromHex("FFFFCC"); })
            .AddCell(c =>
            {
                c.Text = "C";
                c.CellBorder = WordBorder.Thick;
                c.CellBorderColor = WordColor.Black;
            })));

        using var pdf = PdfDocument.Open(new MemoryStream(Export(doc)));

        Assert.True(pdf.NumberOfPages >= 1);
    }

    [Fact]
    public void A_mixed_orientation_document_gives_each_page_its_own_page()
    {
        // The section the break ends states portrait; the document-global statement
        // — the last section's — states landscape. Each page is begun at its own,
        // the way Word paginates a document that mixes the two.
        var doc = WordDocument.Create();
        doc.AddParagraph("Portrait section.");
        doc.AddSection();
        doc.AddParagraph("Landscape section.");

        var section = doc.Model.Elements.OfType<WordSection>().Single();
        section.PageWidthPt = 612;
        section.PageHeightPt = 792;
        doc.Model.PageWidthPt = 792;
        doc.Model.PageHeightPt = 612;

        using var pdf = PdfDocument.Open(new MemoryStream(Export(doc)));

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.True(pdf.GetPage(1).Width < pdf.GetPage(1).Height, "page 1 is not portrait.");
        Assert.True(pdf.GetPage(2).Width > pdf.GetPage(2).Height, "page 2 is not landscape.");
    }

    [Fact]
    public void Each_section_draws_its_own_chrome()
    {
        // The section the break ends states its own header; the section after the
        // break keeps the document's — each page is drawn under the chrome of the
        // section it belongs to.
        var doc = WordDocument.Create();
        doc.Header(h => h.Text("Doc head"));
        doc.AddParagraph("One.");
        doc.AddSection();
        doc.AddParagraph("Two.");

        var section = doc.Model.Elements.OfType<WordSection>().Single();
        section.HeaderContent = new WordPageContent(
            PageContentAlignment.Center, [new WordTextItem("Sec head")]);

        using var pdf = PdfDocument.Open(new MemoryStream(Export(doc)));

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Contains("Sec head", pdf.GetPage(1).Text);
        Assert.DoesNotContain("Sec head", pdf.GetPage(2).Text);
        Assert.Contains("Doc head", pdf.GetPage(2).Text);
    }
}