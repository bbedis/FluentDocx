using FluentDocx.Model;
using FluentDocx.Rendering;
using SkiaSharp;

namespace FluentDocx.Serialization;

/// <summary>
/// Draws a document's pages as raster images: the same composition and the same renderer
/// the PDF exporter runs, onto an <see cref="SKSurface"/> instead of a PDF backend. The
/// geometry is decided once, by the layout, so an image of a page and the PDF's page
/// cannot disagree about where the text goes.
/// </summary>
/// <remarks>
/// The images are encoded at one pixel per point, so a page is drawn at the size the
/// model states in points — an A4 page becomes a 595×842 PNG. That is a preview, not a
/// print raster: a caller that wants a higher resolution scales the PNG, or renders a
/// document whose points are larger. Recorded on <see cref="ToImages"/>.
/// </remarks>
internal static class SkiaImageExporter
{
    /// <summary>
    /// The PNG encoding quality. Lossless, so the quality only decides how much the
    /// encoder tries to compress the white paper — the ink is the same either way.
    /// </summary>
    private const int PngQuality = 100;

    /// <summary>
    /// Draws every composed page of <paramref name="doc"/> as a PNG.
    /// </summary>
    /// <param name="doc">The document to draw.</param>
    /// <returns>
    /// One PNG per page, in document order, each a standalone image of that page at the
    /// size the model states for it — a mixed-orientation document gets images of the
    /// different sizes.
    /// </returns>
    /// <exception cref="ArgumentNullException"><paramref name="doc"/> is null.</exception>
    /// <exception cref="InvalidOperationException">
    /// Skia refused to create a surface for a page — the platform ran out of memory or
    /// the size is not drawable. The document is not at fault.
    /// </exception>
    internal static IReadOnlyList<byte[]> ToImages(WordDocument doc)
    {
        ArgumentNullException.ThrowIfNull(doc);

        // The resolver owns the cached typefaces and is disposed once every page is
        // drawn; the surfaces are disposed before it, so nothing draws afterwards.
        using var resolver = new SkiaFontResolver();
        var measurer = new SkiaTextMeasurer(resolver);
        var pages = SkiaPdfExporter.Compose(doc, measurer);

        var images = new List<byte[]>(pages.Count);
        foreach (var page in pages)
        {
            var context = new PageRenderingContext(
                page.Geometry, doc.Model.Watermark, page.Header, page.Footer, pages.Count);
            var renderer = new SkiaCanvasRenderer(measurer, resolver, context);

            var surface = SKSurface.Create(new SKImageInfo(
                (int)page.Geometry.WidthPt, (int)page.Geometry.HeightPt))
                ?? throw new InvalidOperationException(
                    $"Skia refused a {page.Geometry.WidthPt}x{page.Geometry.HeightPt} surface.");
            using (surface)
            {
                // White paper, as the PDF backend clears it: an image with a transparent
                // background is a different artifact from a page, and a viewer that
                // shows it on a dark background shows a different document.
                surface.Canvas.Clear(SKColors.White);
                renderer.RenderPage(surface.Canvas, page);

                using var snapshot = surface.Snapshot();
                using var data = snapshot.Encode(SKEncodedImageFormat.Png, PngQuality);
                images.Add(data.ToArray());
            }
        }

        return images;
    }
}