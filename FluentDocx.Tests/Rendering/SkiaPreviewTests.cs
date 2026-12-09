using FluentDocx.Model;
using FluentDocx.Rendering;
using FluentDocx.Serialization;
using SkiaSharp;

namespace FluentDocx.Tests.Rendering;

/// <summary>
/// The plan's visual validation: the same layout engine that writes the PDF also draws to
/// an <see cref="SKSurface"/>, and this test writes a PNG of every page of a feature-rich
/// document to <c>samples-output/pdf-preview/</c> so they can be eyeballed against the
/// <c>.docx</c> opened in Word. The PNGs are the artefact; the comparison is human. What
/// is asserted here is that every page composes and encodes — the fidelity itself is
/// read off the pictures, not off a number.
/// </summary>
public sealed class SkiaPreviewTests
{
    private const string OnePixelPng =
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

    [Fact]
    public void A_feature_rich_document_renders_its_pages_to_png_previews()
    {
        var doc = BuildFeatureRichDocument();
        var model = doc.Model;

        var geometry = PageGeometry.Resolve(
            model.PageWidthPt, model.PageHeightPt,
            model.PageOrientation == WordPageOrientation.Landscape,
            model.MarginTopPt, model.MarginBottomPt,
            model.MarginLeftPt, model.MarginRightPt);

        using var resolver = new SkiaFontResolver();
        var measurer = new SkiaTextMeasurer(resolver);

        var blocks = new BlockLayout(measurer, geometry, model.Styles).Layout(model.Elements);
        var pages = new PageComposer(geometry).Compose(blocks);

        var context = new PageRenderingContext(
            geometry,
            model.Watermark,
            SkiaPdfExporter.ToChrome(model.HeaderContent),
            SkiaPdfExporter.ToChrome(model.FooterContent),
            pages.Count);

        var outDir = Path.Combine(RepoRoot(), "samples-output", "pdf-preview");
        Directory.CreateDirectory(outDir);

        var renderer = new SkiaCanvasRenderer(measurer, resolver, context);
        int written = 0;

        foreach (var page in pages)
        {
            var info = new SKImageInfo((int)geometry.WidthPt, (int)geometry.HeightPt);
            using var surface = SKSurface.Create(info);
            Assert.NotNull(surface);

            var canvas = surface!.Canvas;
            canvas.Clear(SKColors.White);
            renderer.RenderPage(canvas, page);

            using var snapshot = surface.Snapshot();
            using var data = snapshot.Encode(SKEncodedImageFormat.Png, 100);
            using (var file = File.Create(Path.Combine(outDir, $"page-{page.PageNumber}.png")))
                data.SaveTo(file);
            written++;
        }

        // A feature-rich document with a long tail paragraph paginates: more than one
        // page is the proof the composer and the renderer agree across a break.
        Assert.True(written > 0);
        Assert.True(pages.Count > 1, "the preview document should paginate to prove the break");
    }

    private static WordDocument BuildFeatureRichDocument()
    {
        var doc = WordDocument.Create();
        doc.Properties(p =>
        {
            p.Author = "FluentDocx";
            p.Title = "Feature-rich preview";
        });

        doc.Header(h => h.Text("Running header ").PageNumber());
        doc.Footer(f => f.AlignCenter().Text("Page ").PageNumber().Text(" of ").TotalPages());
        doc.SetWatermark("DRAFT", WordColor.FromRgb(192, 192, 192), 48);

        doc.AddHeading("Feature-rich preview", 1);
        doc.AddParagraph(r => r.Bold().Text("A bold run ").Italic().Text("and an italic run."));
        doc.AddParagraph(p =>
        {
            p.Text = "A centred paragraph at a larger size.";
            p.FontSize = 14;
            p.Alignment = WordAlignment.Center;
        });

        doc.AddRule(1.5, WordColor.Blue);
        doc.AddBullet("A bulleted item");
        doc.AddNumber("A numbered item");
        doc.AddHyperlink("A hyperlink", "https://example.com");
        doc.AddFootnote("A footnote, rendered inline as the model carries it.");

        doc.AddTable(t =>
        {
            t.Borders(WordBorder.Single, WordColor.Black);
            t.RepeatHeader();
            t.AddRow("Column A", "Column B");
            t.AddRow("alpha", "beta");
            t.AddRow("gamma", "delta");
        });

        doc.AddImage(Convert.FromBase64String(OnePixelPng), "png", 40, 40);

        // A long tail forces the pagination the previews are meant to show: an unbroken
        // run wraps character by character, so this many characters span more than a page.
        doc.AddParagraph(new string('y', 8000));

        return doc;
    }

    /// <summary>
    /// The repository root, walked up from the test bin directory — the anchor the
    /// previews are written relative to, so they land beside the samples' own output.
    /// </summary>
    private static string RepoRoot()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir is not null && !Directory.Exists(Path.Combine(dir.FullName, ".git")))
            dir = dir.Parent;

        return dir?.FullName ?? AppContext.BaseDirectory;
    }
}