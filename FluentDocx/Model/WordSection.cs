namespace FluentDocx.Model;

/// <summary>
/// A section break: starts a new section on a new page. It is an additive element in the
/// flat <see cref="WordDocument.Elements"/> list. The DOCX serializer emits it as an
/// OOXML <c>w:sectPr</c> (SectionStart = nextPage); the PDF exporter renders it as a
/// page break carrying the next section's geometry and chrome.
/// </summary>
/// <remarks>
/// <para>
/// The break carries the geometry and the chrome of the section it <em>ends</em> — the
/// content before it — the way Word's own <c>w:sectPr</c> states the setup of the section
/// above it. A section may state none of it: every side falls back to the document-global
/// statement, and a document that states nothing at all renders on the engine's defaults.
/// </para>
/// </remarks>
internal sealed class WordSection : WordElement
{
    // --- Page geometry (per section, v7 Phase G task 11) ---
    // Null on every side means "the section did not say": the renderer falls back to the
    // document-global statement, and the model's own nulls to the engine's defaults.

    /// <summary>
    /// The section's orientation (<c>w:pgSz/@w:orient</c>), or null — the section stated
    /// no orientation of its own, so the document-global one answers. Stated, it outranks
    /// a size the section inherited: the writers turn the size to match rather than emit
    /// a page whose width and height contradict the orientation.
    /// </summary>
    public WordPageOrientation? Orientation { get; set; }

    /// <summary>The section's page width in points (<c>w:pgSz/@w</c>), or null.</summary>
    public double? PageWidthPt { get; set; }

    /// <summary>The section's page height in points (<c>w:pgSz/@h</c>), or null.</summary>
    public double? PageHeightPt { get; set; }

    /// <summary>The section's top margin in points (<c>w:pgMar/@w:top</c>), or null.</summary>
    public double? MarginTopPt { get; set; }

    /// <summary>The section's bottom margin in points (<c>w:pgMar/@w:bottom</c>), or null.</summary>
    public double? MarginBottomPt { get; set; }

    /// <summary>The section's left margin in points (<c>w:pgMar/@w:left</c>), or null.</summary>
    public double? MarginLeftPt { get; set; }

    /// <summary>The section's right margin in points (<c>w:pgMar/@w:right</c>), or null.</summary>
    public double? MarginRightPt { get; set; }

    /// <summary>
    /// The section's header distance from the page edge in points
    /// (<c>w:pgMar/@w:header</c>), or null — Word's half inch when neither the section
    /// nor the document states one.
    /// </summary>
    public double? HeaderDistancePt { get; set; }

    /// <summary>The section's footer distance from the page edge in points (<c>w:pgMar/@w:footer</c>), or null.</summary>
    public double? FooterDistancePt { get; set; }

    /// <summary>
    /// The section's default tab stop in points (<c>w:cols/@w:space</c>), or null — the
    /// section stated none, so the document-global one answers.
    /// </summary>
    /// <remarks>
    /// <c>w:cols/@w:space</c> is the distance between columns, which in a single-column
    /// section is the <b>default tab stop</b>: where every implicit tab in the section
    /// lands. A writer that states its own constant instead of the source's moves every
    /// tab, and a tabbed line that was inside its wrap threshold can cross it — which
    /// reflows the section and repaginates everything below it.
    /// </remarks>
    public double? TabStopDistancePt { get; set; }

    /// <summary>
    /// The section's document grid line pitch in points (<c>w:docGrid/@w:linePitch</c>),
    /// or null — the section stated none, so the document-global one answers.
    /// </summary>
    public double? DocGridLinePitchPt { get; set; }

    /// <summary>The section's own header content, or null when it states none.</summary>
    public WordPageContent? HeaderContent { get; set; }

    /// <summary>The section's own footer content, or null when it states none.</summary>
    public WordPageContent? FooterContent { get; set; }

    /// <inheritdoc/>
    internal override void Accept(IElementVisitor visitor, IRenderTarget? target) => visitor.Visit(this, target);

    /// <inheritdoc/>
    internal override void ApplyTo(DocumentModel target) => target.Add(Clone());

    /// <summary>
    /// A copy of this break carrying the same section geometry and chrome — the clone a
    /// merge or a batch render adds to its own model.
    /// </summary>
    /// <returns>The copy.</returns>
    internal WordSection Clone() => new()
    {
        Orientation = Orientation,
        PageWidthPt = PageWidthPt,
        PageHeightPt = PageHeightPt,
        MarginTopPt = MarginTopPt,
        MarginBottomPt = MarginBottomPt,
        MarginLeftPt = MarginLeftPt,
        MarginRightPt = MarginRightPt,
        HeaderDistancePt = HeaderDistancePt,
        FooterDistancePt = FooterDistancePt,
        TabStopDistancePt = TabStopDistancePt,
        DocGridLinePitchPt = DocGridLinePitchPt,
        HeaderContent = HeaderContent,
        FooterContent = FooterContent,
    };
}