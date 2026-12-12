using FluentDocx.Model;
using FluentDocx.Serialization;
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

    private static byte[] ExportPdf(WordDocument doc)
    {
        using var stream = new MemoryStream();
        new SkiaPdfExporter().Export(doc, stream);
        return stream.ToArray();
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
    public void LoadPdf_throws_on_a_null_path()
    {
        Assert.Throws<ArgumentNullException>(() => WordDocument.LoadPdf((string)null!));
    }

    [Fact]
    public void LoadPdf_throws_on_a_null_stream()
    {
        Assert.Throws<ArgumentNullException>(() => WordDocument.LoadPdf((Stream)null!));
    }
}