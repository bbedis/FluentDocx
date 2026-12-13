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
    /// <summary>
    /// The families the last <see cref="Export"/> asked for, could not find, and Skia
    /// substituted instead (v7 §G.4). Empty when every family the document named was
    /// there — the families this package ships included.
    /// </summary>
    /// <remarks>
    /// <para>
    /// Reading it means owning the exporter. <see cref="EngineOptions.Pdf"/> is a
    /// factory, so a caller who writes <c>EngineOptions.Default.Pdf()</c> and lets the
    /// answer go has no instance to ask; hold one and hand the same instance to every
    /// document instead.
    /// </para>
    /// <para>
    /// It is per instance and per export, not per document: a second export replaces
    /// what the first recorded.
    /// </para>
    /// </remarks>
    public IReadOnlyCollection<string> Substitutions { get; private set; } = [];

    /// <inheritdoc />
    /// <exception cref="ArgumentNullException">
    /// <paramref name="doc"/> or <paramref name="target"/> is null.
    /// </exception>
    public void Export(WordDocument doc, Stream target)
    {
        ArgumentNullException.ThrowIfNull(doc);
        ArgumentNullException.ThrowIfNull(target);

        // The resolver owns the cached typefaces and is disposed once the pages are
        // written; the PDF document is disposed before it, so nothing draws afterwards.
        using var resolver = new SkiaFontResolver();
        var measurer = new SkiaTextMeasurer(resolver);
        var pages = Compose(doc, measurer);

        using var pdf = SKDocument.CreatePdf(target, ToMetadata(doc.Model));

        foreach (var page in pages)
        {
            // Every canvas is begun at its own page's geometry — Skia places no limit
            // here, the pages are begun per page anyway, and a document that mixes
            // portrait and landscape sections gets each page its own.
            var context = new PageRenderingContext(
                page.Geometry, doc.Model.Watermark, page.Header, page.Footer, pages.Count);
            var renderer = new SkiaCanvasRenderer(measurer, resolver, context);

            var canvas = pdf.BeginPage((float)page.Geometry.WidthPt, (float)page.Geometry.HeightPt);
            // White paper: a Word page is white, and a transparent PDF renders
            // inconsistently across viewers — the clear makes the two agree.
            canvas.Clear(SKColors.White);
            renderer.RenderPage(canvas, page);
            pdf.EndPage();
        }

        // Read before the resolver goes out of scope: the snapshot is the answer to
        // "what did this export have to swap", and it belongs to this export alone.
        Substitutions = resolver.Substitutions;
    }

    /// <summary>
    /// Composes the document's pages: the section ranges, the block layout and the
    /// composer. This is the whole of what the PDF path and the image path share — the
    /// geometry is decided once, by the layout, and two renderers that disagreed about
    /// where text goes could not change it.
    /// </summary>
    /// <param name="doc">The document to compose.</param>
    /// <param name="measurer">The text engine to measure against.</param>
    /// <returns>The composed pages, in document order.</returns>
    /// <remarks>
    /// Neither argument is checked: this is internal, and both callers validate the
    /// document and construct the measurer themselves.
    /// </remarks>
    internal static IReadOnlyList<LaidPage> Compose(WordDocument doc, SkiaTextMeasurer measurer)
    {
        var model = doc.Model;

        // The elements split at every section break: each range carries the geometry and
        // the chrome of the section the break ending it states, the last range the
        // document-global statement. A section that states none of a side falls back to
        // the document-global one, side by side.
        var ranges = SectionRanges(model);

        // The size a run resolves to when nothing states one is the document's own, which
        // a loaded package states under w:docDefaults — not the engine's convention.
        // One layout instance flows every range: the counters carry over a section
        // break, the way Word carries them, while each range wraps into its own box.
        var blocks = new List<LayoutBlock>();
        var layout = new BlockLayout(
            measurer, ranges[0].Geometry, model.Styles,
            model.Defaults?.FontSizePt ?? RunResolver.DefaultFontSizePt);

        for (int range = 0; range < ranges.Count; range++)
        {
            if (range > 0)
            {
                // The break that ended the previous section opens this one: the pages
                // after it are begun at its geometry and drawn under its chrome.
                blocks.Add(new PageBreakBlock
                {
                    Geometry = ranges[range].Geometry,
                    Header = ranges[range].Header,
                    Footer = ranges[range].Footer,
                });
            }

            blocks.AddRange(layout.LayoutRange(ranges[range].Elements, ranges[range].Geometry));
        }

        return new PageComposer(
            ranges[0].Geometry, ranges[0].Header, ranges[0].Footer).Compose(blocks);
    }

    /// <summary>
    /// The document's elements as section ranges: split at every section break, each
    /// range resolved to the geometry and the chrome of the section the break ending it
    /// states — the last range the document-global statement.
    /// </summary>
    private static List<SectionRange> SectionRanges(DocumentModel model)
    {
        var ranges = new List<SectionRange>();
        var elements = new List<WordElement>();

        foreach (var element in model.Elements)
        {
            if (element is WordSection section)
            {
                ranges.Add(ResolveRange(model, section, elements));
                elements = [];
            }
            else
            {
                elements.Add(element);
            }
        }

        ranges.Add(ResolveRange(model, null, elements));
        return ranges;
    }

    /// <summary>Resolves one section range: its geometry, its chrome, its elements.</summary>
    private static SectionRange ResolveRange(
        DocumentModel model, WordSection? section, List<WordElement> elements)
    {
        var width = section?.PageWidthPt ?? model.PageWidthPt;
        var height = section?.PageHeightPt ?? model.PageHeightPt;
        var orientation = section?.Orientation ?? model.PageOrientation;

        // An orientation the section states outranks a size it inherited — the rule the
        // DOCX serializer writes by, so the two engines never disagree about which way a
        // page stands. An unstated side stays unstated for Resolve to default.
        if (section?.Orientation is { } stated
            && width is double statedWidthPt
            && height is double statedHeightPt
            && (statedWidthPt > statedHeightPt) != (stated == WordPageOrientation.Landscape))
        {
            (width, height) = (statedHeightPt, statedWidthPt);
        }

        var geometry = PageGeometry.Resolve(
            width,
            height,
            orientation == WordPageOrientation.Landscape,
            section?.MarginTopPt ?? model.MarginTopPt,
            section?.MarginBottomPt ?? model.MarginBottomPt,
            section?.MarginLeftPt ?? model.MarginLeftPt,
            section?.MarginRightPt ?? model.MarginRightPt,
            section?.HeaderDistancePt ?? model.HeaderDistancePt,
            section?.FooterDistancePt ?? model.FooterDistancePt);

        return new SectionRange(
            geometry,
            ToChrome(section?.HeaderContent ?? model.HeaderContent),
            ToChrome(section?.FooterContent ?? model.FooterContent),
            elements);
    }

    /// <summary>One section's flow: the box and chrome it states, and its elements.</summary>
    /// <param name="Geometry">The geometry the section's pages are begun at.</param>
    /// <param name="Header">The section's header, or null for none.</param>
    /// <param name="Footer">The section's footer, or null for none.</param>
    /// <param name="Elements">The section's elements, in order.</param>
    private sealed record SectionRange(
        PageGeometry Geometry, PageChrome? Header, PageChrome? Footer,
        IReadOnlyList<WordElement> Elements);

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