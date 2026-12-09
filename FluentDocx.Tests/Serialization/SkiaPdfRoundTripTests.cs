using FluentDocx.Model;
using FluentDocx.Serialization;
using UglyToad.PdfPig;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// The plan's round-trip: build a document, save it as <c>.docx</c>, load it back, export
/// the loaded document to PDF, and read the text and the geometry out of the result. What
/// survives the <c>.docx</c> hop is the proof the loader and the Skia engine agree about
/// the model — the text is read with PdfPig, the plan's validation dep, test-only.
/// </summary>
public sealed class SkiaPdfRoundTripTests : IDisposable
{
    private readonly string _dir =
        Path.Combine(Path.GetTempPath(), "fluentdocx-skia-roundtrip-" + Guid.NewGuid().ToString("N"));

    private readonly SkiaPdfExporter _exporter = new();

    public SkiaPdfRoundTripTests() => Directory.CreateDirectory(_dir);

    public void Dispose()
    {
        try { Directory.Delete(_dir, recursive: true); }
        catch (IOException) { /* a temp directory we cannot remove is not a test failure */ }
    }

    private byte[] ExportToPdf(WordDocument doc)
    {
        using var stream = new MemoryStream();
        _exporter.Export(doc, stream);
        return stream.ToArray();
    }

    [Fact]
    public void A_built_document_survives_the_docx_hop_and_renders_its_text()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("The quick brown fox.");
        doc.AddTable(t => t.AddRow("alpha", "beta"));

        var docxPath = Path.Combine(_dir, "roundtrip.docx");
        doc.SaveAs(docxPath);

        var loaded = WordDocument.Load(docxPath);
        using var pdf = PdfDocument.Open(new MemoryStream(ExportToPdf(loaded)));
        var text = pdf.GetPage(1).Text;

        Assert.Contains("quick", text);
        Assert.Contains("fox.", text);
        Assert.Contains("alpha", text);
        Assert.Contains("beta", text);
    }

    [Fact]
    public void The_page_geometry_survives_the_docx_hop()
    {
        var doc = WordDocument.Create();
        doc.Landscape().AddParagraph("Wide.");

        var docxPath = Path.Combine(_dir, "landscape.docx");
        doc.SaveAs(docxPath);

        var loaded = WordDocument.Load(docxPath);
        using var pdf = PdfDocument.Open(new MemoryStream(ExportToPdf(loaded)));
        var page = pdf.GetPage(1);

        // The landscape flag is carried through the .docx and the page comes out wide.
        Assert.True(page.Width > page.Height);
    }

    [Fact]
    public void ARound_tripped_document_carries_the_writer_s_default_geometry()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("Body.");

        var docxPath = Path.Combine(_dir, "plain.docx");
        doc.SaveAs(docxPath);

        var loaded = WordDocument.Load(docxPath);
        using var pdf = PdfDocument.Open(new MemoryStream(ExportToPdf(loaded)));
        var page = pdf.GetPage(1);

        // The .docx writer states Letter when the document states no geometry, and the
        // round-trip carries it through: the PDF comes out Letter, not the renderer's A4.
        Assert.InRange(page.Width, 611, 613);
        Assert.InRange(page.Height, 791, 793);
    }

    [Fact]
    public void ADirect_export_with_no_geometry_falls_back_to_A4()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("Body.");

        // No .docx hop: the model states no geometry, so the renderer answers A4.
        using var pdf = PdfDocument.Open(new MemoryStream(ExportToPdf(doc)));
        var page = pdf.GetPage(1);

        Assert.InRange(page.Width, 594, 596);
        Assert.InRange(page.Height, 841, 843);
    }

    [Fact]
    public void ATall_document_paginates_across_the_docx_hop()
    {
        var doc = WordDocument.Create();
        for (int i = 0; i < 60; i++)
            doc.AddParagraph($"Line {i} of a long document.");

        var docxPath = Path.Combine(_dir, "tall.docx");
        doc.SaveAs(docxPath);

        var loaded = WordDocument.Load(docxPath);
        using var pdf = PdfDocument.Open(new MemoryStream(ExportToPdf(loaded)));

        Assert.True(pdf.NumberOfPages > 1);
    }
}