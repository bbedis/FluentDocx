using System.Text;
using FluentDocx.Model;
using FluentDocx.Serialization;
using SkiaSharp;
using UglyToad.PdfPig;

namespace FluentDocx.Tests.Operations;

/// <summary>
/// v7 §G.1 — PDF → DOCX. The documents are exported through the Skia exporter and read
/// back through <see cref="WordDocument.LoadPdf"/>: the round trip is the test, and the
/// reconstruction's stated limits (plan §6/§9) are asserted, not assumed. The font
/// family is never asserted exactly — it resolves from the system (the §9 probe saw
/// Carlito on this machine); the tests assert what the reconstruction promises
/// regardless of face: text, size, and a subset-tag-free family name.
/// </summary>
public sealed class PdfToDocxTests : IDisposable
{
    private readonly string _tempDir =
        Path.Combine(Path.GetTempPath(), "fluentdocx-g1-tests-" + Guid.NewGuid().ToString("N"));

    private const string OnePixelPng =
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

    private static byte[] ExportPdf(WordDocument doc)
    {
        using var stream = new MemoryStream();
        new SkiaPdfExporter().Export(doc, stream);
        return stream.ToArray();
    }

    private static byte[] MakeJpeg()
    {
        using var surface = SKSurface.Create(new SKImageInfo(4, 4));
        using var image = surface.Snapshot();
        using var data = image.Encode(SKEncodedImageFormat.Jpeg, 90);
        return data.ToArray();
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempDir))
            Directory.Delete(_tempDir, recursive: true);
    }

    [Fact]
    public void LoadPdf_reconstructs_text_and_sizes_at_a_size_change()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.FontSize(18).Text("Title here."));
        doc.AddParagraph(r => r.FontSize(12).Text("Body paragraph."));

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        var paragraphs = reconstructed.Elements.OfType<WordParagraph>().ToList();
        Assert.Equal(2, paragraphs.Count);
        Assert.Equal("Title here.", paragraphs[0].FullText);
        Assert.Equal("Body paragraph.", paragraphs[1].FullText);
        Assert.Equal(18.0, paragraphs[0].Runs[0].FontSize);
        Assert.Equal(12.0, paragraphs[1].Runs[0].FontSize);
        // The subset tag is stripped (§9.5); the family itself is system-resolved.
        var fontName = paragraphs[0].Runs[0].FontName;
        Assert.False(string.IsNullOrEmpty(fontName));
        Assert.DoesNotContain('+', fontName!);
    }

    [Fact]
    public void LoadPdf_tells_a_paragraph_break_from_a_wrap()
    {
        // §9.4 recorded these two as geometrically identical, so the reconstruction
        // merged them. They are not: a renderer breaks a line at the last word that
        // fits, so a line whose next word would have fitted in the column ended a
        // paragraph, and one whose next word did not fit ran on. The column is the
        // page's width less the leftmost glyph, which is as close as a page gets to
        // stating its right margin — and this document sets its two side margins
        // equal, as most do.
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.FontSize(12).Text("First paragraph."));
        doc.AddParagraph(r => r.FontSize(12).Text("Second paragraph."));
        doc.AddParagraph(r => r.FontSize(12).Text(
            "A paragraph long enough that the renderer has to break it across two " +
            "lines of the column, which is the case the other two are not."));

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        var paragraphs = reconstructed.Elements.OfType<WordParagraph>().ToList();
        Assert.Equal(3, paragraphs.Count);
        Assert.Equal("First paragraph.", paragraphs[0].FullText);
        Assert.Equal("Second paragraph.", paragraphs[1].FullText);
        Assert.Contains("break it across two", paragraphs[2].FullText);
        Assert.Contains("which is the case", paragraphs[2].FullText);
    }

    [Fact]
    public void LoadPdf_restores_the_space_a_wrap_dropped()
    {
        // One paragraph that wraps: the join restores the word separator the wrap lost,
        // so the reconstructed text equals the original (§9.10, §4.3).
        const string longText =
            "The quick brown fox jumps over the lazy dog and then keeps running " +
            "through the field until the sun goes down behind the distant hills.";
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.FontSize(12).Text(longText));

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        var paragraphs = reconstructed.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.Equal(longText, paragraphs[0].FullText);
    }

    [Fact]
    public void LoadPdf_carries_the_page_size_from_the_pdf()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("Geometry probe.");
        var bytes = ExportPdf(doc);

        double expectedWidth, expectedHeight;
        using (var pdf = PdfDocument.Open(new MemoryStream(bytes)))
        {
            expectedWidth = pdf.GetPage(1).Width;
            expectedHeight = pdf.GetPage(1).Height;
        }

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(bytes));

        Assert.Equal(expectedWidth, reconstructed.Model.PageWidthPt!.Value, precision: 6);
        Assert.Equal(expectedHeight, reconstructed.Model.PageHeightPt!.Value, precision: 6);
    }

    [Fact]
    public void LoadPdf_reads_landscape_orientation_from_a_wide_page()
    {
        var doc = WordDocument.Create();
        doc.Model.PageWidthPt = 792;
        doc.Model.PageHeightPt = 612;
        doc.AddParagraph("Wide page.");

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        Assert.Equal(WordPageOrientation.Landscape, reconstructed.Model.PageOrientation);
    }

    [Fact]
    public void LoadPdf_carries_per_page_geometry_as_sections()
    {
        // The exporter gives each section its own page geometry (the same setup as
        // SkiaPdfExporterTests' mixed-orientation test); the reconstruction reads
        // it back: the size change ends the portrait group with a section break
        // carrying that geometry, and the document-global statement — the last
        // section's — is the landscape page's.
        var doc = WordDocument.Create();
        doc.AddParagraph("Portrait section.");
        doc.AddSection();
        doc.AddParagraph("Landscape section.");

        var section = doc.Model.Elements.OfType<WordSection>().Single();
        section.PageWidthPt = 612;
        section.PageHeightPt = 792;
        doc.Model.PageWidthPt = 792;
        doc.Model.PageHeightPt = 612;

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        var elements = reconstructed.Elements.ToList();
        Assert.Equal(3, elements.Count);
        Assert.IsType<WordParagraph>(elements[0]);
        var sectionBreak = Assert.IsType<WordSection>(elements[1]);
        Assert.IsType<WordParagraph>(elements[2]);
        Assert.Equal(612, sectionBreak.PageWidthPt);
        Assert.Equal(792, sectionBreak.PageHeightPt);
        Assert.Equal(792, reconstructed.Model.PageWidthPt);
        Assert.Equal(612, reconstructed.Model.PageHeightPt);
        Assert.Equal(WordPageOrientation.Landscape, reconstructed.Model.PageOrientation);
    }

    [Fact]
    public void LoadPdf_reads_every_page_of_a_multipage_document()
    {
        var doc = WordDocument.Create();
        for (var i = 0; i < 80; i++)
            doc.AddParagraph(r => r.FontSize(12).Text($"Line {i} of a long document."));

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        var text = string.Concat(reconstructed.Elements.OfType<WordParagraph>().Select(p => p.FullText));
        Assert.Contains("Line 0 of a long document.", text);
        Assert.Contains("Line 79 of a long document.", text);
    }

    [Fact]
    public void LoadPdf_round_trips_through_a_saved_docx()
    {
        Directory.CreateDirectory(_tempDir);
        var docxPath = Path.Combine(_tempDir, "round-trip.docx");

        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.FontSize(16).Text("Round trip."));
        using (var pdfStream = new MemoryStream(ExportPdf(doc)))
        {
            var reconstructed = WordDocument.LoadPdf(pdfStream);
            reconstructed.SaveAs(docxPath);
        }

        using var reloaded = WordDocument.Load(docxPath);
        var paragraph = Assert.Single(reloaded.Elements.OfType<WordParagraph>());
        Assert.Equal("Round trip.", paragraph.FullText);
        Assert.Equal(16.0, paragraph.Runs[0].FontSize);
    }

    [Fact]
    public void LoadPdf_recovers_a_png_image_with_its_placement()
    {
        var doc = WordDocument.Create();
        doc.AddImage(Convert.FromBase64String(OnePixelPng), "png", 10, 10);

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        var image = Assert.Single(reconstructed.Elements.OfType<WordImage>());
        Assert.NotEmpty(image.Data);
        Assert.Equal("png", image.Format);
        // The placement in points, within the rounding the PDF carries.
        Assert.InRange(image.WidthPt!.Value, 9, 11);
        Assert.InRange(image.HeightPt!.Value, 9, 11);
    }

    [Fact]
    public void LoadPdf_recovers_a_jpeg_image()
    {
        // The exporter decodes and re-encodes (SKImage.FromEncodedData), so the PDF
        // may carry the JPEG directly or as a re-encoded bitmap — either door must
        // recover the image; the format is whatever the PDF carried.
        var doc = WordDocument.Create();
        doc.AddImage(MakeJpeg(), "jpeg", 12, 12);

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        var image = Assert.Single(reconstructed.Elements.OfType<WordImage>());
        Assert.NotEmpty(image.Data);
        Assert.Contains(image.Format, new[] { "png", "jpeg" });
    }

    [Fact]
    public void LoadPdf_interleaves_an_image_at_its_place_in_the_flow()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.FontSize(18).Text("Above the image."));
        doc.AddImage(Convert.FromBase64String(OnePixelPng), "png", 10, 10);
        doc.AddParagraph(r => r.FontSize(12).Text("Below the image."));

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        var elements = reconstructed.Elements.ToList();
        Assert.Equal(3, elements.Count);
        Assert.IsType<WordParagraph>(elements[0]);
        Assert.IsType<WordImage>(elements[1]);
        Assert.IsType<WordParagraph>(elements[2]);
        Assert.Equal("Above the image.", ((WordParagraph)elements[0]).FullText);
        Assert.Equal("Below the image.", ((WordParagraph)elements[2]).FullText);
    }

    [Fact]
    public void LoadPdf_throws_on_a_null_path()
    {
        Assert.Throws<ArgumentNullException>(() => WordDocument.LoadPdf((string)null!));
    }

    [Fact]
    public void LoadPdf_throws_on_a_null_stream()
    {
        Assert.Throws<ArgumentNullException>(() => WordDocument.LoadPdf((Stream)null!));
    }

    [Fact]
    public void LoadPdf_throws_on_a_null_path_with_options()
    {
        Assert.Throws<ArgumentNullException>(
            () => WordDocument.LoadPdf((string)null!, EngineOptions.Default));
    }

    [Fact]
    public void LoadPdf_throws_on_a_null_stream_with_options()
    {
        Assert.Throws<ArgumentNullException>(
            () => WordDocument.LoadPdf((Stream)null!, EngineOptions.Default));
    }

    [Fact]
    public void LoadPdf_uses_the_injected_importer_seam()
    {
        // The seam replaces the engine: the marker importer runs instead of PdfPig, so the
        // reconstructed document carries the marker and none of the PDF's own text.
        var source = WordDocument.Create();
        source.AddParagraph("PdfPig would reconstruct this.");
        var options = EngineOptions.Default with { PdfImporter = () => new MarkerImporter() };

        using var reconstructed =
            WordDocument.LoadPdf(new MemoryStream(ExportPdf(source)), options);

        var paragraphs = reconstructed.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.Equal("imported through the seam", paragraphs[0].FullText);
    }

    [Fact]
    public void LoadPdf_reads_a_pdf_from_a_path()
    {
        Directory.CreateDirectory(_tempDir);
        var pdfPath = Path.Combine(_tempDir, "from-path.pdf");
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.FontSize(14).Text("Read from a file path."));
        File.WriteAllBytes(pdfPath, ExportPdf(doc));

        using var reconstructed = WordDocument.LoadPdf(pdfPath);

        var paragraphs = reconstructed.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.Equal("Read from a file path.", paragraphs[0].FullText);
    }

    [Fact]
    public async Task LoadPdfAsync_reads_a_pdf_from_a_path()
    {
        Directory.CreateDirectory(_tempDir);
        var pdfPath = Path.Combine(_tempDir, "async.pdf");
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.FontSize(14).Text("Read asynchronously."));
        await File.WriteAllBytesAsync(pdfPath, ExportPdf(doc));

        using var reconstructed = await WordDocument.LoadPdfAsync(pdfPath);

        var paragraphs = reconstructed.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.Equal("Read asynchronously.", paragraphs[0].FullText);
    }

    [Fact]
    public async Task LoadPdfAsync_throws_on_a_null_path()
    {
        await Assert.ThrowsAsync<ArgumentNullException>(() => WordDocument.LoadPdfAsync(null!));
    }

    [Fact]
    public void LoadPdf_reads_a_pdf_from_a_path_with_options()
    {
        Directory.CreateDirectory(_tempDir);
        var pdfPath = Path.Combine(_tempDir, "from-path-options.pdf");
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.FontSize(14).Text("Read from a path with options."));
        File.WriteAllBytes(pdfPath, ExportPdf(doc));

        using var reconstructed = WordDocument.LoadPdf(pdfPath, EngineOptions.Default);

        var paragraphs = reconstructed.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.Equal("Read from a path with options.", paragraphs[0].FullText);
    }

    [Fact]
    public void LoadPdf_reads_bold_and_italic_from_the_font_details()
    {
        // The promise is faithfulness to the PDF on any machine, not a fixed face name:
        // the model carries what the PDF's own font details state. The exporter resolves
        // bold/italic to real faces where installed (Carlito-Bold, Arial-ItalicMT on this
        // machine) and synthesises elsewhere; the flags follow the PDF either way. The
        // three sizes split into three paragraphs (§9.4).
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.FontSize(18).Bold().Text("Bold text."));
        doc.AddParagraph(r => r.FontSize(14).Italic().Text("Italic text."));
        doc.AddParagraph(r => r.FontSize(12).Text("Plain text."));

        var bytes = ExportPdf(doc);

        using var pdf = PdfDocument.Open(new MemoryStream(bytes));
        var letters = pdf.GetPages().SelectMany(p => p.Letters).ToList();
        var pdfBold = letters.First(l => l.Value == "B").FontDetails?.IsBold ?? false;
        var pdfItalic = letters.First(l => l.Value == "I").FontDetails?.IsItalic ?? false;

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(bytes));
        var paragraphs = reconstructed.Elements.OfType<WordParagraph>().ToList();
        Assert.Equal(3, paragraphs.Count);

        // Bold and italic follow what the PDF states — faithful on any machine.
        Assert.Equal(pdfBold, paragraphs[0].Runs[0].Bold is true);
        Assert.Equal(pdfItalic, paragraphs[1].Runs[0].Italic is true);
        // Plain text is never flagged, whatever the machine.
        Assert.Null(paragraphs[2].Runs[0].Bold);
        Assert.Null(paragraphs[2].Runs[0].Italic);
    }

    [Fact]
    public void LoadPdf_reads_bold_and_italic_together()
    {
        // One run carrying both flags — the combined face (Carlito-BoldItalic on this
        // machine) reports IsBold and IsItalic both true; the reconstruction reads them.
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.FontSize(16).Bold().Italic().Text("Bold italic text."));

        var bytes = ExportPdf(doc);

        using var pdf = PdfDocument.Open(new MemoryStream(bytes));
        var letters = pdf.GetPages().SelectMany(p => p.Letters).ToList();
        var first = letters.First(l => l.Value == "B");
        var pdfBold = first.FontDetails?.IsBold ?? false;
        var pdfItalic = first.FontDetails?.IsItalic ?? false;

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(bytes));
        var paragraph = Assert.Single(reconstructed.Elements.OfType<WordParagraph>());

        Assert.Equal(pdfBold, paragraph.Runs[0].Bold is true);
        Assert.Equal(pdfItalic, paragraph.Runs[0].Italic is true);
    }

    [Fact]
    public void LoadPdf_recovers_a_hyperlink_onto_its_run()
    {
        // The Skia exporter writes no link annotations, so the hyperlinks slice is
        // tested against a handcrafted PDF (probe 2026-12-13: PdfPig maps an
        // annotation's letters to the page's own letter instances, so the URI lands
        // on exactly the covered runs).
        var bytes = BuildPdfWithLink("Hello world", "https://example.com/link", "70 714 160 728");

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(bytes));

        var paragraph = Assert.Single(reconstructed.Elements.OfType<WordParagraph>());
        Assert.Equal("Hello world", paragraph.FullText);
        var run = Assert.Single(paragraph.Runs);
        Assert.Equal("https://example.com/link", run.HyperlinkUrl);
    }

    [Fact]
    public void LoadPdf_splits_runs_at_a_link_boundary()
    {
        // The rect stops before "world" (base-14 Helvetica widths are fixed, so the
        // split is deterministic): the covered text keeps the URI, the rest does not.
        var bytes = BuildPdfWithLink("Hello world", "https://example.com/link", "70 714 100 728");

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(bytes));

        var paragraph = Assert.Single(reconstructed.Elements.OfType<WordParagraph>());
        Assert.Equal("Hello world", paragraph.FullText);
        var runs = paragraph.Runs.ToList();
        Assert.True(runs.Count >= 2);
        Assert.StartsWith("Hello", runs[0].Text);
        Assert.Equal("https://example.com/link", runs[0].HyperlinkUrl);
        Assert.EndsWith("world", runs[^1].Text);
        Assert.Null(runs[^1].HyperlinkUrl);
    }

    [Fact]
    public void LoadPdf_an_all_linked_paragraph_reads_back_as_a_word_hyperlink()
    {
        // The loader's existing shape (predating this slice): a paragraph whose entire
        // content is links reads back as WordHyperlink elements — text + URL, the
        // paragraph's own formatting not carried across the docx round trip. Recorded
        // here, not changed here: the fidelity work is deferred (plan of 2026-12-12).
        Directory.CreateDirectory(_tempDir);
        var docxPath = Path.Combine(_tempDir, "all-linked.docx");
        var bytes = BuildPdfWithLink("Hello world", "https://example.com/link", "70 714 160 728");

        using (var pdfStream = new MemoryStream(bytes))
        {
            var reconstructed = WordDocument.LoadPdf(pdfStream);
            reconstructed.SaveAs(docxPath);
        }

        using var reloaded = WordDocument.Load(docxPath);
        var hyperlink = Assert.Single(reloaded.Elements.OfType<WordHyperlink>());
        Assert.Equal("Hello world", hyperlink.Text);
        Assert.Equal("https://example.com/link", hyperlink.Url);
    }

    [Fact]
    public void LoadPdf_a_mixed_paragraph_keeps_its_link_on_the_run()
    {
        // Partial coverage — "Hello " linked, "world" plain: one paragraph whose
        // runs keep their places, the linked run carrying the URL and the plain
        // run carrying none. The serializer emits w:hyperlink around the linked
        // run only, so the loader keeps the paragraph whole.
        Directory.CreateDirectory(_tempDir);
        var docxPath = Path.Combine(_tempDir, "mixed.docx");
        var bytes = BuildPdfWithLink("Hello world", "https://example.com/link", "70 714 100 728");

        using (var pdfStream = new MemoryStream(bytes))
        {
            var reconstructed = WordDocument.LoadPdf(pdfStream);
            reconstructed.SaveAs(docxPath);
        }

        using var reloaded = WordDocument.Load(docxPath);
        var paragraph = Assert.Single(reloaded.Elements.OfType<WordParagraph>());
        Assert.Equal("Hello world", paragraph.FullText);
        Assert.Equal("https://example.com/link", paragraph.Runs[0].HyperlinkUrl);
        Assert.Null(paragraph.Runs[^1].HyperlinkUrl);
    }

    [Fact]
    public void LoadPdf_recovers_bullet_items()
    {
        // The exporter draws each bullet's "•" marker as glyphs ahead of the text;
        // the reconstruction reads the marker back as a list item and strips it.
        var doc = WordDocument.Create();
        doc.AddBullet("First item.");
        doc.AddBullet("Second item.");

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        var items = reconstructed.Elements.OfType<WordListItem>().ToList();
        Assert.Equal(2, items.Count);
        Assert.Equal("First item.", items[0].FullText);
        Assert.Equal("Second item.", items[1].FullText);
        Assert.All(items, item => Assert.False(item.IsNumbered));
    }

    [Fact]
    public void LoadPdf_reads_the_bullet_levels_from_their_indent()
    {
        // The level is geometric: the markers' X clusters into ranks and the hanging
        // gap puts the text one gap past the bullet — the CV's page 2 states three
        // levels at +18/+54/+90 pt and the import wrote one flat indent for all.
        // The last two lines are the guard's case: a line beginning with the letter
        // 'o' is prose, not a marker — at the column's left edge ("octobre 2025") or
        // wrapped at a bullet's column ("operations", the 'o' unbroken by a space).
        var bytes = BuildPdfWithBullets();

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(bytes));

        var items = reconstructed.Elements.OfType<WordListItem>().ToList();
        Assert.Equal(3, items.Count);
        Assert.Equal(new[] { 0, 1, 2 }, items.Select(item => item.IndentLevel));
        Assert.Equal(new double?[] { 36, 72, 90 }, items.Select(item => item.LeftIndent));
        Assert.All(items, item => Assert.Equal(18.0, item.HangingIndent));

        var paragraphs = reconstructed.Elements.OfType<WordParagraph>().ToList();
        Assert.Equal(2, paragraphs.Count);
        Assert.Equal("octobre 2025", paragraphs[0].FullText);
        Assert.Equal("operations logistiques.", paragraphs[1].FullText);
    }

    /// <summary>
    /// A minimal PDF with three markers at three indents and one prose line at the
    /// column's left edge — the bullet-levels slice needs the geometry the Skia
    /// exporter does not draw (it states no per-level offset). The text is never
    /// escaped (test-only, plain ASCII).
    /// </summary>
    private static byte[] BuildPdfWithBullets()
    {
        var stream = string.Join("\n", new[]
        {
            "BT /F1 12 Tf 90 700 Td (o First level.) Tj ET",
            "BT /F1 12 Tf 126 686 Td (o Second level.) Tj ET",
            "BT /F1 12 Tf 144 672 Td (o Third level.) Tj ET",
            "BT /F1 12 Tf 72 658 Td (octobre 2025) Tj ET",
            "BT /F1 10 Tf 108 630 Td (operations logistiques.) Tj ET",
        });

        var objs = new[]
        {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            $"<< /Length {Encoding.UTF8.GetByteCount(stream)} >>\nstream\n{stream}\nendstream",
        };

        var sb = new StringBuilder("%PDF-1.4\n");
        var offsets = new List<int>();
        for (var i = 0; i < objs.Length; i++)
        {
            offsets.Add(Encoding.UTF8.GetByteCount(sb.ToString()));
            sb.Append(i + 1).Append(" 0 obj\n").Append(objs[i]).Append("\nendobj\n");
        }

        var xrefPos = Encoding.UTF8.GetByteCount(sb.ToString());
        sb.Append("xref\n0 ").Append(objs.Length + 1).Append("\n0000000000 65535 f \n");
        foreach (var off in offsets)
            sb.Append(off.ToString("D10")).Append(" 00000 n \n");
        sb.Append("trailer\n<< /Size ").Append(objs.Length + 1)
            .Append(" /Root 1 0 R >>\nstartxref\n").Append(xrefPos).Append("\n%%EOF");
        return Encoding.UTF8.GetBytes(sb.ToString());
    }

    [Fact]
    public void LoadPdf_recovers_numbered_items()
    {
        var doc = WordDocument.Create();
        doc.AddNumber("Step one.");
        doc.AddNumber("Step two.");

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        var items = reconstructed.Elements.OfType<WordListItem>().ToList();
        Assert.Equal(2, items.Count);
        Assert.All(items, item => Assert.True(item.IsNumbered));
        Assert.Equal("Step one.", items[0].FullText);
        Assert.Equal("Step two.", items[1].FullText);
    }

    [Fact]
    public void LoadPdf_keeps_list_items_in_flow_with_paragraphs()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.FontSize(14).Text("Heading."));
        doc.AddBullet("Item under the heading.");
        doc.AddParagraph(r => r.FontSize(12).Text("Closing paragraph."));

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        var elements = reconstructed.Elements.ToList();
        Assert.Equal(3, elements.Count);
        Assert.IsType<WordParagraph>(elements[0]);
        Assert.IsType<WordListItem>(elements[1]);
        Assert.IsType<WordParagraph>(elements[2]);
    }

    [Fact]
    public void LoadPdf_does_not_read_a_decimal_as_a_list_marker()
    {
        // Digits, a period, then a digit: a number, not a numbered marker.
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.FontSize(12).Text("3.14 is pi, not a list item."));

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        Assert.Empty(reconstructed.Elements.OfType<WordListItem>());
        var paragraph = Assert.Single(reconstructed.Elements.OfType<WordParagraph>());
        Assert.Equal("3.14 is pi, not a list item.", paragraph.FullText);
    }

    [Fact]
    public void LoadPdf_promotes_larger_paragraphs_to_headings()
    {
        // The headings heuristic: the body size is the most frequent one (12 ×2),
        // the larger sizes rank downward — 18 → level 1, 14 → level 2. The size
        // stays as run formatting; the level is stamped on top (a PDF carries no
        // style information, the size is the only evidence). Neighbouring paragraphs
        // alternate sizes so the §9.4 same-size merge does not collapse the document.
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.FontSize(18).Text("Title."));
        doc.AddParagraph(r => r.FontSize(12).Text("Body one."));
        doc.AddParagraph(r => r.FontSize(14).Text("Section."));
        doc.AddParagraph(r => r.FontSize(12).Text("Body two."));

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        var paragraphs = reconstructed.Elements.OfType<WordParagraph>().ToList();
        Assert.Equal(4, paragraphs.Count);
        Assert.Equal(1, paragraphs[0].HeadingLevel);
        Assert.Null(paragraphs[1].HeadingLevel);
        Assert.Equal(2, paragraphs[2].HeadingLevel);
        Assert.Null(paragraphs[3].HeadingLevel);
    }

    [Fact]
    public void LoadPdf_promotes_nothing_when_one_size_dominates()
    {
        // One size throughout: it is the body by definition, nothing stands above
        // it, nothing is a heading — the conservative case of the heuristic.
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.FontSize(18).Text("The only size in the document."));

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        var paragraph = Assert.Single(reconstructed.Elements.OfType<WordParagraph>());
        Assert.Null(paragraph.HeadingLevel);
    }

    [Fact]
    public void LoadPdf_recovers_rotated_text_as_text()
    {
        // The exporter never writes rotated text, so the slice is tested against a
        // handcrafted PDF (probe 2026-12-13): Rotate90 reads top-to-bottom,
        // Rotate270 bottom-to-top, both banded on their constant X. The sizes
        // differ so the §9.4 merge keeps the three lines apart; the diagonal
        // (Other) is skipped — recorded, not papered over — and must not appear.
        var bytes = BuildPdfWithRotatedText();

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(bytes));

        var paragraphs = reconstructed.Elements.OfType<WordParagraph>().ToList();
        Assert.Equal(3, paragraphs.Count);

        // Flow order: top of page first — the 16 pt line (Y up to ~738) leads.
        Assert.Equal("Vertical up", paragraphs[0].FullText);
        Assert.Equal(16.0, paragraphs[0].Runs[0].FontSize);
        Assert.Equal("Vertical down", paragraphs[1].FullText);
        Assert.Equal(14.0, paragraphs[1].Runs[0].FontSize);
        Assert.Equal("Horizontal plain", paragraphs[2].FullText);

        var allText = string.Concat(paragraphs.Select(p => p.FullText));
        Assert.DoesNotContain("Diagonal", allText);
    }

    /// <summary>
    /// A minimal PDF with one line per orientation — horizontal, Rotate90 (text
    /// matrix <c>0 -1 1 0</c>), Rotate270 (<c>0 1 -1 0</c>) and a 45° diagonal —
    /// at three sizes so the reconstruction keeps them apart. The text is never
    /// escaped (test-only, plain ASCII).
    /// </summary>
    private static byte[] BuildPdfWithRotatedText()
    {
        var stream = string.Join("\n", new[]
        {
            "BT /F1 12 Tf 72 400 Td (Horizontal plain) Tj ET",
            "BT /F1 14 Tf 0 -1 1 0 200 680 Tm (Vertical down) Tj ET",
            "BT /F1 16 Tf 0 1 -1 0 100 650 Tm (Vertical up) Tj ET",
            "BT /F1 12 Tf 0.7071 0.7071 -0.7071 0.7071 300 500 Tm (Diagonal) Tj ET",
        });

        var objs = new[]
        {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            $"<< /Length {Encoding.UTF8.GetByteCount(stream)} >>\nstream\n{stream}\nendstream",
        };

        var sb = new StringBuilder("%PDF-1.4\n");
        var offsets = new List<int>();
        for (var i = 0; i < objs.Length; i++)
        {
            offsets.Add(Encoding.UTF8.GetByteCount(sb.ToString()));
            sb.Append(i + 1).Append(" 0 obj\n").Append(objs[i]).Append("\nendobj\n");
        }

        var xrefPos = Encoding.UTF8.GetByteCount(sb.ToString());
        sb.Append("xref\n0 ").Append(objs.Length + 1).Append("\n0000000000 65535 f \n");
        foreach (var off in offsets)
            sb.Append(off.ToString("D10")).Append(" 00000 n \n");
        sb.Append("trailer\n<< /Size ").Append(objs.Length + 1)
            .Append(" /Root 1 0 R >>\nstartxref\n").Append(xrefPos).Append("\n%%EOF");
        return Encoding.UTF8.GetBytes(sb.ToString());
    }

    /// <summary>
    /// A minimal PDF carrying one /Link annotation over plain Helvetica text — the
    /// exporter writes no annotations, so the hyperlinks slice needs a handcrafted
    /// source. The text is never escaped (test-only, plain ASCII).
    /// </summary>
    private static byte[] BuildPdfWithLink(string text, string uri, string rect)
    {
        var content = $"BT /F1 12 Tf 72 720 Td ({text}) Tj ET";
        var objs = new[]
        {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R /Annots [6 0 R] >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            $"<< /Length {content.Length} >>\nstream\n{content}\nendstream",
            $"<< /Type /Annot /Subtype /Link /Rect [{rect}] /Border [0 0 0] /A << /S /URI /URI ({uri}) >> >>",
        };

        var sb = new StringBuilder("%PDF-1.4\n");
        var offsets = new List<int>();
        for (var i = 0; i < objs.Length; i++)
        {
            offsets.Add(Encoding.UTF8.GetByteCount(sb.ToString()));
            sb.Append(i + 1).Append(" 0 obj\n").Append(objs[i]).Append("\nendobj\n");
        }

        var xrefPos = Encoding.UTF8.GetByteCount(sb.ToString());
        sb.Append("xref\n0 ").Append(objs.Length + 1).Append("\n0000000000 65535 f \n");
        foreach (var off in offsets)
            sb.Append(off.ToString("D10")).Append(" 00000 n \n");
        sb.Append("trailer\n<< /Size ").Append(objs.Length + 1)
            .Append(" /Root 1 0 R >>\nstartxref\n").Append(xrefPos).Append("\n%%EOF");
        return Encoding.UTF8.GetBytes(sb.ToString());
    }

    [Fact]
    public void LoadPdf_recovers_a_bordered_table_as_a_word_table()
    {
        // The tables slice: the exporter draws the table's rules as stroked paths
        // (probe 2026-12-13 — a 3×3 grid is twenty thin rectangles), and the
        // reconstruction reads the grid back. The paragraph beside the table must
        // survive, and the table's letters must not also appear in the flow — the
        // grid consumes them. One paragraph only: a second same-size paragraph on
        // the other side would merge with this one (§9.4 — the table is not in the
        // letter stream the paragraph grouping sees).
        var doc = WordDocument.Create();
        doc.AddParagraph("Before.");
        doc.AddTable(t => t
            .AddRow("Name", "Role", "City")
            .AddRow("Bacem", "Developer", "Tunis")
            .AddRow("Alice", "Designer", "Paris")
            .Borders(WordBorder.Single));

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        var elements = reconstructed.Elements.ToList();
        Assert.Equal(2, elements.Count);
        Assert.IsType<WordParagraph>(elements[0]);
        Assert.Equal("Before.", ((WordParagraph)elements[0]).FullText);

        var table = Assert.IsType<WordTable>(elements[1]);
        Assert.Equal(3, table.Rows.Count);
        Assert.All(table.Rows, row => Assert.Equal(3, row.Cells.Count));
        Assert.Equal("Name", CellText(table.Rows[0].Cells[0]));
        Assert.Equal("Role", CellText(table.Rows[0].Cells[1]));
        Assert.Equal("City", CellText(table.Rows[0].Cells[2]));
        Assert.Equal("Bacem", CellText(table.Rows[1].Cells[0]));
        Assert.Equal("Developer", CellText(table.Rows[1].Cells[1]));
        Assert.Equal("Tunis", CellText(table.Rows[1].Cells[2]));
        Assert.Equal("Alice", CellText(table.Rows[2].Cells[0]));
        Assert.Equal("Designer", CellText(table.Rows[2].Cells[1]));
        Assert.Equal("Paris", CellText(table.Rows[2].Cells[2]));

        // The rules were drawn, so the table states single borders on every side;
        // the column widths come from the boundary levels — three, one per column.
        // The exact widths are font-dependent (the family resolves from the system)
        // and are not asserted.
        Assert.Equal(6, table.BorderSides.Count);
        Assert.Equal(3, table.ColumnWidthValues.Count);
    }

    [Fact]
    public void LoadPdf_keeps_a_fully_bordered_paragraph_a_paragraph()
    {
        // Four lines — two horizontal, two vertical — are a 2×2 grid, below the
        // slice's two-rows-and-two-columns floor: a bordered paragraph is a
        // paragraph, not a table. The false-positive guard, recorded in §6.
        var doc = WordDocument.Create();
        doc.AddParagraph(p =>
        {
            p.Text = "A callout.";
            p.Borders(WordBorderSide.Top, WordBorder.Single);
            p.Borders(WordBorderSide.Left, WordBorder.Single);
            p.Borders(WordBorderSide.Bottom, WordBorder.Single);
            p.Borders(WordBorderSide.Right, WordBorder.Single);
        });

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        Assert.Empty(reconstructed.Elements.OfType<WordTable>());
        var paragraph = Assert.Single(reconstructed.Elements.OfType<WordParagraph>());
        Assert.Equal("A callout.", paragraph.FullText);
    }

    [Fact]
    public void LoadPdf_keeps_a_single_row_table_as_text()
    {
        // The floor again from the other side: a one-row table states two row
        // boundaries, below the two-rows floor — it stays text, recorded in §6.
        var doc = WordDocument.Create();
        doc.AddTable(t => t
            .AddRow("Name", "Role", "City")
            .Borders(WordBorder.Single));

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        Assert.Empty(reconstructed.Elements.OfType<WordTable>());
        var text = string.Concat(
            reconstructed.Elements.OfType<WordParagraph>().Select(p => p.FullText));
        Assert.Contains("Name", text);
        Assert.Contains("Role", text);
        Assert.Contains("City", text);
    }

    [Fact]
    public void LoadPdf_carries_cell_run_formatting()
    {
        // A cell's letters keep the run formatting they carry — the bold cell
        // reads back bold, the plain cell does not (FontDetails, §4.4/§9.6).
        var doc = WordDocument.Create();
        doc.AddTable(t => t
            .AddRow(r => r
                .AddCell(c =>
                {
                    c.Text = "Bold cell";
                    c.Bold = true;
                })
                .AddCell("Plain"))
            .AddRow("Second", "Row")
            .Borders(WordBorder.Single));

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        var table = Assert.Single(reconstructed.Elements.OfType<WordTable>());
        Assert.Equal(2, table.Rows.Count);

        var bold = Assert.Single(
            table.Rows[0].Cells[0].Elements.OfType<WordParagraph>()).Runs;
        Assert.Equal("Bold cell", string.Concat(bold.Select(run => run.Text)));
        Assert.All(bold, run => Assert.Equal(true, run.Bold));

        var plain = Assert.Single(
            table.Rows[0].Cells[1].Elements.OfType<WordParagraph>()).Runs;
        Assert.All(plain, run => Assert.Null(run.Bold));
    }

    [Fact]
    public void LoadPdf_ends_a_paragraph_at_a_gap_wider_than_the_line_pitch()
    {
        // A blank line is a whole pitch of nothing, so the gap says the paragraph
        // ended where the size change could not: the CV's body is one size all the
        // way down and its paragraphs are told apart by the space between them. The
        // blank line comes back as the empty paragraph that put the height there, and
        // every paragraph the document had comes back — five in, five out.
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.FontSize(12).Text("Alpha"));
        doc.AddParagraph(r => r.FontSize(12).Text(""));
        doc.AddParagraph(r => r.FontSize(12).Text("Beta"));
        doc.AddParagraph(r => r.FontSize(12).Text("Gamma"));
        doc.AddParagraph(r => r.FontSize(12).Text("Delta"));

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        var paragraphs = reconstructed.Elements.OfType<WordParagraph>().ToList();
        Assert.Equal(5, paragraphs.Count);
        Assert.Equal("Alpha", paragraphs[0].FullText);
        Assert.Equal(string.Empty, paragraphs[1].FullText);
        Assert.Equal("Beta", paragraphs[2].FullText);
        Assert.Equal("Gamma", paragraphs[3].FullText);
        Assert.Equal("Delta", paragraphs[4].FullText);
    }

    [Fact]
    public void LoadPdf_puts_back_as_many_blank_lines_as_the_gap_holds()
    {
        // The gap is a whole number of pitches, so it says how many blank lines the
        // source had and not merely that one was there: the CV's 41.34 pt gap on a
        // 12.65 pt pitch is three pitches, and reading it as a flag put one blank
        // back where the source had two. The page carries ordinary lines too, because
        // the pitch is the page's modal gap and two lines would measure the blank's
        // own gap as the pitch. No size is stated: a blank stands at the mark's face
        // and a stated size on the text alone would make the two different heights,
        // which is not the gap a whole number of pitches is measured on.
        var doc = WordDocument.Create();
        doc.AddParagraph("Alpha");
        doc.AddParagraph(string.Empty);
        doc.AddParagraph(string.Empty);
        doc.AddParagraph("Beta");
        doc.AddParagraph("Gamma");
        doc.AddParagraph("Delta");
        doc.AddParagraph("Epsilon");

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        var paragraphs = reconstructed.Elements.OfType<WordParagraph>().ToList();
        Assert.Equal(7, paragraphs.Count);
        Assert.Equal("Alpha", paragraphs[0].FullText);
        Assert.Equal(2, paragraphs.Count(p => string.IsNullOrEmpty(p.FullText)));
        Assert.Equal(string.Empty, paragraphs[1].FullText);
        Assert.Equal(string.Empty, paragraphs[2].FullText);
        Assert.Equal("Beta", paragraphs[3].FullText);
        Assert.Equal("Epsilon", paragraphs[6].FullText);
    }

    [Fact]
    public void LoadPdf_reads_the_column_the_page_draws_its_lines_from()
    {
        // No glyph starts left of the column, so the leftmost one is the margin. It
        // is worth stating: an unstated margin is this engine's own, and a column of
        // a different width re-wraps every paragraph into a different number of lines.
        var doc = WordDocument.Create();
        doc.PageSetup(p => p.Margins(72, 72, 50, 72));
        doc.AddParagraph("Where the text starts.");

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        Assert.Equal(50, reconstructed.Model.MarginLeftPt!.Value, precision: 0);
    }

    [Fact]
    public void LoadPdf_states_a_page_boundary_where_the_pdf_ends_a_page()
    {
        // The PDF's pages are the only pagination evidence there is. Without stating
        // them the reconstruction's own reflow runs the rest of the document onto the
        // page the source ended — a thirteen-page CV came back as nine.
        var doc = WordDocument.Create();
        for (var i = 0; i < 150; i++)
            doc.AddParagraph($"Line {i} of a document long enough to run past a page.");

        var bytes = ExportPdf(doc);
        int pages;
        using (var pdf = PdfDocument.Open(new MemoryStream(bytes)))
            pages = pdf.NumberOfPages;

        Assert.True(pages > 1, "the fixture must span more than one page.");

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(bytes));

        Assert.Equal(pages - 1, reconstructed.Elements.OfType<WordSection>().Count());
    }

    /// <summary>The text of a reconstructed cell — its elements' runs, concatenated.</summary>
    private static string CellText(WordCell cell) =>
        string.Concat(cell.Elements.OfType<WordParagraph>().SelectMany(p => p.Runs).Select(r => r.Text));

    /// <summary>A test double for the <see cref="IPdfImporter"/> seam — proves the engine is
    /// substitutable without touching PdfPig.</summary>
    private sealed class MarkerImporter : IPdfImporter
    {
        public void Import(WordDocument target, Stream source)
        {
            target.AddParagraph("imported through the seam");
        }
    }
}