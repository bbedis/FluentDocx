using System.Buffers.Binary;
using FluentDocx.Model;
using FluentDocx.Serialization;
using SkiaSharp;
using UglyToad.PdfPig;

namespace FluentDocx.Tests.Rendering;

/// <summary>
/// §G.2: the same layout engine the PDF exporter runs, rasterised. These tests assert the
/// artefact's shape — one PNG per page, each at the size the model states for that page,
/// with ink on it — because the fidelity of the ink is read off the pictures by hand
/// (see <see cref="SkiaPreviewTests"/>), not off a number.
/// </summary>
public sealed class SkiaImageExporterTests
{
    private static readonly byte[] PngSignature = [137, 80, 78, 71, 13, 10, 26, 10];

    [Fact]
    public void ToImages_returns_one_png_per_page()
    {
        using var doc = WordDocument.Create();
        doc.AddParagraph("One.");
        doc.AddSection();
        doc.AddParagraph("Two.");

        var images = doc.ToImages();

        Assert.Equal(2, images.Count);
        foreach (var image in images)
            Assert.True(image.Take(8).SequenceEqual(PngSignature), "not a PNG.");
    }

    [Fact]
    public void ToImages_agrees_with_the_pdf_page_count()
    {
        using var doc = WordDocument.Create();
        doc.AddParagraph("One.");
        doc.AddSection();
        doc.AddParagraph("Two.");
        doc.AddSection();
        doc.AddParagraph("Three.");

        using var pdf = ExportPdf(doc);
        var images = doc.ToImages();

        Assert.Equal(pdf.NumberOfPages, images.Count);
    }

    [Fact]
    public void ToImages_gives_each_page_its_own_size()
    {
        using var doc = WordDocument.Create();
        doc.AddParagraph("One.");
        doc.AddSection();
        doc.AddParagraph("Two.");
        doc.AddSection();
        doc.AddParagraph("Three.");

        doc.PageSetup(1, p => p.Landscape());

        var images = doc.ToImages();

        // One pixel per point, so an A4 page is 595x842 and a landscape one turns round.
        Assert.Equal((595, 841), PngSize(images[0]));
        Assert.Equal((841, 595), PngSize(images[1]));
        Assert.Equal((595, 841), PngSize(images[2]));
    }

    [Fact]
    public void ToImages_draws_ink_on_a_page_that_has_text()
    {
        using var blank = WordDocument.Create();
        using var written = WordDocument.Create();
        written.AddParagraph("Ink.");

        Assert.Equal(0, InkCount(blank.ToImages()[0]));
        Assert.True(InkCount(written.ToImages()[0]) > 0, "the page drew nothing.");
    }

    [Fact]
    public void ToImages_works_on_a_document_loaded_from_disk()
    {
        var path = Path.Combine(Path.GetTempPath(), $"fluentdocx-images-{Guid.NewGuid():N}.docx");
        try
        {
            using (var built = WordDocument.Create())
            {
                built.AddParagraph("Loaded.");
                built.SaveAs(path);
            }

            using var loaded = WordDocument.Load(path);
            var images = loaded.ToImages();

            Assert.Single(images);
            Assert.True(images[0].Take(8).SequenceEqual(PngSignature), "not a PNG.");
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void ToImages_rejects_a_null_document()
    {
        Assert.Throws<ArgumentNullException>(() => SkiaImageExporter.ToImages(null!));
    }

    /// <summary>
    /// Reads a PNG's IHDR: the width and height, as the document states them in points.
    /// </summary>
    private static (int Width, int Height) PngSize(byte[] png)
    {
        Assert.True(png.Take(8).SequenceEqual(PngSignature), "not a PNG.");
        return (BinaryPrimitives.ReadInt32BigEndian(png.AsSpan(16)),
                BinaryPrimitives.ReadInt32BigEndian(png.AsSpan(20)));
    }

    /// <summary>
    /// How many pixels are not white — zero for a page that drew nothing.
    /// </summary>
    private static int InkCount(byte[] png)
    {
        using var bitmap = SKBitmap.Decode(png);
        Assert.NotNull(bitmap);

        var ink = 0;
        for (var y = 0; y < bitmap!.Height; y++)
            for (var x = 0; x < bitmap.Width; x++)
                if (bitmap.GetPixel(x, y) != SKColors.White)
                    ink++;

        return ink;
    }

    private static PdfDocument ExportPdf(WordDocument doc)
    {
        var stream = new MemoryStream();
        EngineOptions.Default.Pdf().Export(doc, stream);
        stream.Position = 0;
        return PdfDocument.Open(stream);
    }
}