namespace FluentDocx.Model;

/// <summary>
/// The page setup of one section, or of the whole document: its orientation, its page
/// size, its margins and its header and footer distance. Fluent — every method returns
/// <c>this</c> — and every value is in points, the model's unit convention.
/// </summary>
/// <remarks>
/// <para>
/// A value the setup does not state is not written, so the document-global statement
/// answers for it and, failing that, the writer's own default — "unset" is not "zero".
/// That is what lets one section differ from the rest without the rest moving: a section
/// states only the sides it wants to differ.
/// </para>
/// <para>
/// Reached through <see cref="WordDocument.PageSetup(Action{PageSetup})"/> for the
/// document-global setup and
/// <see cref="WordDocument.AddSection(Action{PageSetup})"/> for one section. Both
/// serializers and the PDF engine read the same sides, side by side.
/// </para>
/// <para>
/// <see cref="Landscape"/> and <see cref="Portrait"/> state the orientation and leave
/// the page size alone; <see cref="PageSize"/> states a size. The two are independent —
/// an orientation stated on a page whose size says otherwise turns the size to match,
/// the way Word reads <c>w:orient</c>, so the written page never contradicts itself.
/// </para>
/// </remarks>
public sealed class PageSetup
{
    internal WordPageOrientation? Orientation { get; private set; }

    internal double? WidthPt { get; private set; }

    internal double? HeightPt { get; private set; }

    internal double? MarginTopPt { get; private set; }

    internal double? MarginBottomPt { get; private set; }

    internal double? MarginLeftPt { get; private set; }

    internal double? MarginRightPt { get; private set; }

    internal double? HeaderDistancePt { get; private set; }

    internal double? FooterDistancePt { get; private set; }

    /// <summary>States the page as landscape — wider than tall.</summary>
    /// <returns>This setup, for chaining.</returns>
    public PageSetup Landscape()
    {
        Orientation = WordPageOrientation.Landscape;
        return this;
    }

    /// <summary>States the page as portrait — taller than wide.</summary>
    /// <returns>This setup, for chaining.</returns>
    public PageSetup Portrait()
    {
        Orientation = WordPageOrientation.Portrait;
        return this;
    }

    /// <summary>States the page size, in points.</summary>
    /// <param name="widthPt">The page width.</param>
    /// <param name="heightPt">The page height.</param>
    /// <returns>This setup, for chaining.</returns>
    /// <exception cref="ArgumentOutOfRangeException">A side is not positive.</exception>
    public PageSetup PageSize(double widthPt, double heightPt)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(widthPt, nameof(widthPt));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(heightPt, nameof(heightPt));
        WidthPt = widthPt;
        HeightPt = heightPt;
        return this;
    }

    /// <summary>States the four page margins, in points.</summary>
    /// <param name="topPt">The top margin.</param>
    /// <param name="bottomPt">The bottom margin.</param>
    /// <param name="leftPt">The left margin.</param>
    /// <param name="rightPt">The right margin.</param>
    /// <returns>This setup, for chaining.</returns>
    /// <exception cref="ArgumentOutOfRangeException">A margin is negative.</exception>
    public PageSetup Margins(double topPt, double bottomPt, double leftPt, double rightPt)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(topPt, nameof(topPt));
        ArgumentOutOfRangeException.ThrowIfNegative(bottomPt, nameof(bottomPt));
        ArgumentOutOfRangeException.ThrowIfNegative(leftPt, nameof(leftPt));
        ArgumentOutOfRangeException.ThrowIfNegative(rightPt, nameof(rightPt));
        MarginTopPt = topPt;
        MarginBottomPt = bottomPt;
        MarginLeftPt = leftPt;
        MarginRightPt = rightPt;
        return this;
    }

    /// <summary>States the header's distance from the page edge, in points.</summary>
    /// <param name="headerPt">The distance.</param>
    /// <returns>This setup, for chaining.</returns>
    /// <exception cref="ArgumentOutOfRangeException">The distance is negative.</exception>
    public PageSetup HeaderDistance(double headerPt)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(headerPt, nameof(headerPt));
        HeaderDistancePt = headerPt;
        return this;
    }

    /// <summary>States the footer's distance from the page edge, in points.</summary>
    /// <param name="footerPt">The distance.</param>
    /// <returns>This setup, for chaining.</returns>
    /// <exception cref="ArgumentOutOfRangeException">The distance is negative.</exception>
    public PageSetup FooterDistance(double footerPt)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(footerPt, nameof(footerPt));
        FooterDistancePt = footerPt;
        return this;
    }

    // A side the setup states replaces what was there; a side it does not state is left
    // alone, so the document-global statement — or the writer's default — answers for it.
    // The setup is a statement, not a fill-in: reading it as one is what would let
    // PageSetup(p => p.Margins(36, …)) leave a margin it was told to move where it was.

    /// <summary>Writes the stated sides onto a section break.</summary>
    /// <param name="section">The break to write onto.</param>
    /// <exception cref="ArgumentNullException"><paramref name="section"/> is <see langword="null"/>.</exception>
    internal void ApplyTo(WordSection section)
    {
        ArgumentNullException.ThrowIfNull(section);
        section.Orientation = Orientation ?? section.Orientation;
        section.PageWidthPt = WidthPt ?? section.PageWidthPt;
        section.PageHeightPt = HeightPt ?? section.PageHeightPt;
        section.MarginTopPt = MarginTopPt ?? section.MarginTopPt;
        section.MarginBottomPt = MarginBottomPt ?? section.MarginBottomPt;
        section.MarginLeftPt = MarginLeftPt ?? section.MarginLeftPt;
        section.MarginRightPt = MarginRightPt ?? section.MarginRightPt;
        section.HeaderDistancePt = HeaderDistancePt ?? section.HeaderDistancePt;
        section.FooterDistancePt = FooterDistancePt ?? section.FooterDistancePt;
    }

    /// <summary>Writes the stated sides onto the document-global statement.</summary>
    /// <param name="model">The model to write onto.</param>
    /// <exception cref="ArgumentNullException"><paramref name="model"/> is <see langword="null"/>.</exception>
    internal void ApplyTo(DocumentModel model)
    {
        ArgumentNullException.ThrowIfNull(model);
        model.PageWidthPt = WidthPt ?? model.PageWidthPt;
        model.PageHeightPt = HeightPt ?? model.PageHeightPt;
        model.MarginTopPt = MarginTopPt ?? model.MarginTopPt;
        model.MarginBottomPt = MarginBottomPt ?? model.MarginBottomPt;
        model.MarginLeftPt = MarginLeftPt ?? model.MarginLeftPt;
        model.MarginRightPt = MarginRightPt ?? model.MarginRightPt;
        model.HeaderDistancePt = HeaderDistancePt ?? model.HeaderDistancePt;
        model.FooterDistancePt = FooterDistancePt ?? model.FooterDistancePt;

        // An orientation stated here turns the size the document now states, so the
        // statement reaches the page: a loaded document states its size, and a writer
        // cannot tell a stated portrait from the model's default one. Reading the
        // statement rather than the model is what keeps an unstated orientation from
        // turning a page nobody asked to turn.
        if (Orientation is { } orientation)
        {
            model.PageOrientation = orientation;
            if (model.PageWidthPt is double width && model.PageHeightPt is double height
                && (width > height) != (orientation == WordPageOrientation.Landscape))
            {
                (model.PageWidthPt, model.PageHeightPt) = (height, width);
            }
        }
    }
}