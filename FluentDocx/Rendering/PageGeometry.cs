namespace FluentDocx.Rendering;

/// <summary>
/// The page a document is laid out on: its size and its margins, all in points — the
/// model's unit convention, so no conversion happens anywhere in the engine.
/// </summary>
/// <remarks>
/// <para>
/// Where the document states nothing, the defaults are the ones the plan records:
/// A4 oriented by the model (matching the QuestPDF path's default) with Word's
/// one-inch margins. An explicit width or height wins over the orientation-derived
/// A4, side by side, as in Word — a document that states a width and no height gets
/// its width on an A4-tall page.
/// </para>
/// </remarks>
internal sealed class PageGeometry
{
    /// <summary>A4's width in points, portrait.</summary>
    public const double A4WidthPt = 595.28;

    /// <summary>A4's height in points, portrait.</summary>
    public const double A4HeightPt = 841.89;

    /// <summary>Word's default margin: one inch, in points.</summary>
    public const double DefaultMarginPt = 72.0;

    /// <summary>
    /// Word's default header and footer distance from the page edge: half an inch, the
    /// <c>w:pgMar/@w:header</c>/<c>@w:footer</c> the Word template carries — where a
    /// document states none, the chrome stands at this fixed distance from the edge.
    /// </summary>
    public const double DefaultChromeDistancePt = 36.0;

    /// <summary>The page's width in points.</summary>
    public double WidthPt { get; }

    /// <summary>The page's height in points.</summary>
    public double HeightPt { get; }

    /// <summary>The top margin in points.</summary>
    public double MarginTopPt { get; }

    /// <summary>The bottom margin in points.</summary>
    public double MarginBottomPt { get; }

    /// <summary>The left margin in points.</summary>
    public double MarginLeftPt { get; }

    /// <summary>The right margin in points.</summary>
    public double MarginRightPt { get; }

    /// <summary>The header's distance from the page's top edge in points.</summary>
    public double HeaderDistancePt { get; }

    /// <summary>The footer's distance from the page's bottom edge in points.</summary>
    public double FooterDistancePt { get; }

    /// <summary>The width content may use: the page less the side margins.</summary>
    public double ContentWidth => WidthPt - MarginLeftPt - MarginRightPt;

    /// <summary>The height content may use: the page less the top and bottom margins.</summary>
    public double ContentHeight => HeightPt - MarginTopPt - MarginBottomPt;

    /// <summary>Creates a geometry from explicit values, all in points.</summary>
    /// <param name="widthPt">The page width.</param>
    /// <param name="heightPt">The page height.</param>
    /// <param name="marginTopPt">The top margin.</param>
    /// <param name="marginBottomPt">The bottom margin.</param>
    /// <param name="marginLeftPt">The left margin.</param>
    /// <param name="marginRightPt">The right margin.</param>
    public PageGeometry(
        double widthPt, double heightPt,
        double marginTopPt, double marginBottomPt,
        double marginLeftPt, double marginRightPt,
        double headerDistancePt = DefaultChromeDistancePt,
        double footerDistancePt = DefaultChromeDistancePt)
    {
        WidthPt = widthPt;
        HeightPt = heightPt;
        MarginTopPt = marginTopPt;
        MarginBottomPt = marginBottomPt;
        MarginLeftPt = marginLeftPt;
        MarginRightPt = marginRightPt;
        HeaderDistancePt = headerDistancePt;
        FooterDistancePt = footerDistancePt;
    }

    /// <summary>
    /// Resolves a geometry from what the document states, answering A4 (oriented by
    /// <paramref name="landscape"/>) and one-inch margins where a side is unstated.
    /// </summary>
    /// <param name="widthPt">The stated page width, or null.</param>
    /// <param name="heightPt">The stated page height, or null.</param>
    /// <param name="landscape">Whether the document is landscape.</param>
    /// <param name="marginTopPt">The stated top margin, or null.</param>
    /// <param name="marginBottomPt">The stated bottom margin, or null.</param>
    /// <param name="marginLeftPt">The stated left margin, or null.</param>
    /// <param name="marginRightPt">The stated right margin, or null.</param>
    /// <param name="headerDistancePt">The stated header distance, or null.</param>
    /// <param name="footerDistancePt">The stated footer distance, or null.</param>
    /// <returns>The resolved geometry.</returns>
    public static PageGeometry Resolve(
        double? widthPt, double? heightPt, bool landscape,
        double? marginTopPt, double? marginBottomPt,
        double? marginLeftPt, double? marginRightPt,
        double? headerDistancePt = null, double? footerDistancePt = null)
    {
        double width = widthPt ?? (landscape ? A4HeightPt : A4WidthPt);
        double height = heightPt ?? (landscape ? A4WidthPt : A4HeightPt);

        return new PageGeometry(
            width, height,
            marginTopPt ?? DefaultMarginPt,
            marginBottomPt ?? DefaultMarginPt,
            marginLeftPt ?? DefaultMarginPt,
            marginRightPt ?? DefaultMarginPt,
            headerDistancePt ?? DefaultChromeDistancePt,
            footerDistancePt ?? DefaultChromeDistancePt);
    }
}