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
    public void LoadPdf_merges_same_size_paragraphs_into_one()
    {
        // The stated limitation (§9.4): two paragraphs at one size are geometrically
        // identical to one wrapped paragraph, so the reconstruction merges them.
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.FontSize(12).Text("First paragraph."));
        doc.AddParagraph(r => r.FontSize(12).Text("Second paragraph."));

        using var reconstructed = WordDocument.LoadPdf(new MemoryStream(ExportPdf(doc)));

        var paragraphs = reconstructed.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.Contains("First paragraph.", paragraphs[0].FullText);
        Assert.Contains("Second paragraph.", paragraphs[0].FullText);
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