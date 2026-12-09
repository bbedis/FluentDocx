using FluentDocx.Model;

namespace FluentDocx.Rendering;

/// <summary>
/// How a header or footer sits on the page. A rendering-local enum rather than the
/// model's own: <c>Rendering/</c> reads the model's <em>public</em> surface, and the
/// model's page-content alignment is internal — the exporter maps one onto the other.
/// </summary>
internal enum ChromeAlignment
{
    /// <summary>Flush with the left margin.</summary>
    Left,

    /// <summary>Centred across the content box.</summary>
    Center,

    /// <summary>Flush with the right margin.</summary>
    Right,
}

/// <summary>What a header/footer item resolves to when the page is drawn.</summary>
internal enum ChromeField
{
    /// <summary>The item's literal text.</summary>
    None,

    /// <summary>The page's number — what a PAGE field resolves to.</summary>
    PageNumber,

    /// <summary>The document's total page count — what a NUMPAGES field resolves to.</summary>
    TotalPages,
}

/// <summary>
/// One item of a header or footer, with its field already marked for resolution: the
/// renderer draws the literal text, or the number the page it is drawn on supplies.
/// </summary>
/// <param name="Text">The literal text; empty for a field.</param>
/// <param name="Field">What the item resolves to.</param>
internal sealed record ChromeItem(string Text, ChromeField Field);

/// <summary>
/// A document-global header or footer, ready to draw: one alignment and the ordered
/// items. The exporter maps the model's page content onto this so the renderer never
/// reads a model internal — the same discipline the rest of <c>Rendering/</c> follows.
/// </summary>
/// <param name="Alignment">How the whole header or footer sits on the page.</param>
/// <param name="Items">The text spans and fields, in order.</param>
internal sealed record PageChrome(ChromeAlignment Alignment, IReadOnlyList<ChromeItem> Items);

/// <summary>
/// Everything the renderer draws a page from, bundled so <see cref="SkiaCanvasRenderer"/>
/// takes one argument and the exporter owns the mapping from the model: the page box,
/// the watermark, the header and footer, and the total page count a NUMPAGES field
/// resolves to.
/// </summary>
/// <param name="Geometry">The page box every placement is measured against.</param>
/// <param name="Watermark">The watermark configuration, or null for none.</param>
/// <param name="Header">The document-global header, or null for none.</param>
/// <param name="Footer">The document-global footer, or null for none.</param>
/// <param name="TotalPages">How many pages the document composed into.</param>
internal sealed record PageRenderingContext(
    PageGeometry Geometry,
    WordWatermark? Watermark,
    PageChrome? Header,
    PageChrome? Footer,
    int TotalPages);