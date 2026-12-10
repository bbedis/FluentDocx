using FluentDocx.Model;
using FluentDocx.Rendering;
using SkiaSharp;

namespace FluentDocx.Serialization;

/// <summary>
/// An <see cref="IPdfExporter"/> backed by SkiaSharp's Skia: the layout engine composes
/// the pages — the same pagination the QuestPDF path performs, over the same model — and
/// Skia's PDF backend writes them as real vector PDF, embedding the font subsets it
/// draws. Selected per document through <see cref="EngineOptions.Pdf"/>; the QuestPDF
/// exporter remains the default until the two have been compared and the plan's task 5
/// flips the switch.
/// </summary>
/// <remarks>
/// <para>
/// The page geometry is the model's: a loaded document's <c>w:pgSz</c>/<c>w:pgMar</c>
/// are honoured, and a document that states nothing is laid out on A4 — oriented by the
/// model — with Word's one-inch margins.
/// </para>
/// <para>
/// Skia types stop here and in <c>Rendering/</c>: the public surface is
/// <see cref="IPdfExporter"/> over the model, as everywhere else in the library.
/// </para>
/// </remarks>
/// <example>
/// <code>
/// var options = EngineOptions.Default with { Pdf = () => new SkiaPdfExporter() };
/// using var doc = WordDocument.Create(options);
/// doc.AddParagraph("Hello.").SavePdf("hello.pdf");
/// </code>
/// </example>
public sealed class SkiaPdfExporter : IPdfExporter
{
    /// <inheritdoc />
    /// <exception cref="ArgumentNullException">
    /// <paramref name="doc"/> or <paramref name="target"/> is null.
    /// </exception>
    public void Export(WordDocument doc, Stream target)
    {
        ArgumentNullException.ThrowIfNull(doc);
        ArgumentNullException.ThrowIfNull(target);

        var model = doc.Model;

        var geometry = PageGeometry.Resolve(
            model.PageWidthPt, model.PageHeightPt,
            model.PageOrientation == WordPageOrientation.Landscape,
            model.MarginTopPt, model.MarginBottomPt,
            model.MarginLeftPt, model.MarginRightPt);

        // The resolver owns the cached typefaces and is disposed once the pages are
        // written; the PDF document is disposed before it, so nothing draws afterwards.
        using var resolver = new SkiaFontResolver();
        var measurer = new SkiaTextMeasurer(resolver);

        // The size a run resolves to when nothing states one is the document's own, which
        // a loaded package states under w:docDefaults — not the engine's convention.
        var blocks = new BlockLayout(
            measurer, geometry, model.Styles,
            model.Defaults?.FontSizePt ?? RunResolver.DefaultFontSizePt).Layout(model.Elements);
        var pages = new PageComposer(geometry).Compose(blocks);

        var context = new PageRenderingContext(
            geometry, model.Watermark,
            ToChrome(model.HeaderContent), ToChrome(model.FooterContent),
            pages.Count);

        using var pdf = SKDocument.CreatePdf(target, ToMetadata(model));
        var renderer = new SkiaCanvasRenderer(measurer, resolver, context);

        foreach (var page in pages)
        {
            var canvas = pdf.BeginPage((float)geometry.WidthPt, (float)geometry.HeightPt);
            // White paper: a Word page is white, and a transparent PDF renders
            // inconsistently across viewers — the clear makes the two agree.
            canvas.Clear(SKColors.White);
            renderer.RenderPage(canvas, page);
            pdf.EndPage();
        }
    }

    /// <summary>
    /// Maps the model's header or footer onto what the renderer draws; a document with
    /// no header or footer maps to null, and the renderer draws nothing. Internal so the
    /// preview path draws the same chrome the PDF does, from the same mapping.
    /// </summary>
    internal static PageChrome? ToChrome(WordPageContent? content) =>
        content is null
            ? null
            : new PageChrome(
                content.Alignment switch
                {
                    PageContentAlignment.Center => ChromeAlignment.Center,
                    PageContentAlignment.Right => ChromeAlignment.Right,
                    _ => ChromeAlignment.Left,
                },
                [.. content.Items.Select(ToChromeItem)]);

    /// <summary>Maps one header/footer item: a literal span, or a field to resolve.</summary>
    internal static ChromeItem ToChromeItem(WordPageContentItem item) => item switch
    {
        WordTextItem text => new ChromeItem(text.Text, ChromeField.None),
        WordFieldItem field => new ChromeItem(
            string.Empty,
            field.Kind == WordFieldKind.NumPages ? ChromeField.TotalPages : ChromeField.PageNumber),
        _ => new ChromeItem(string.Empty, ChromeField.None),
    };

    /// <summary>
    /// The PDF metadata the QuestPDF path carried — author, title, subject, keywords —
    /// from the model's properties. What the document does not state stays out.
    /// </summary>
    private static SKDocumentPdfMetadata ToMetadata(DocumentModel model)
    {
        var metadata = new SKDocumentPdfMetadata();
        var properties = model.Properties;

        if (!string.IsNullOrEmpty(properties.Author)) metadata.Author = properties.Author;
        if (!string.IsNullOrEmpty(properties.Title)) metadata.Title = properties.Title;
        if (!string.IsNullOrEmpty(properties.Subject)) metadata.Subject = properties.Subject;
        if (!string.IsNullOrEmpty(properties.Keywords)) metadata.Keywords = properties.Keywords;

        return metadata;
    }
}