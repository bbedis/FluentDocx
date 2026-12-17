namespace FluentDocx.Model;

/// <summary>
/// A document's content: its elements in order, plus the side data a serializer needs —
/// named styles, properties, header and footer, page orientation and the watermark.
/// </summary>
/// <remarks>
/// <para>
/// <see cref="WordDocument"/> is the fluent surface over this model. Keeping the two apart
/// is what lets content be read, cloned and transformed without going through the builder
/// API, and keeps the builder a builder: it accumulates, it does not own.
/// </para>
/// <para>
/// Elements arrive through <see cref="Add"/> and clone themselves through
/// <see cref="WordElement.ApplyTo"/>, so adding an element type stays additive — a new
/// override, never a new case in a loop here.
/// </para>
/// </remarks>
internal sealed class DocumentModel
{
    private readonly List<WordElement> _elements = new();
    private readonly Dictionary<string, WordStyle> _styles = new();

    /// <summary>The elements in document order.</summary>
    public IReadOnlyList<WordElement> Elements => _elements.AsReadOnly();

    /// <summary>The registered styles, keyed by name.</summary>
    public IReadOnlyDictionary<string, WordStyle> Styles => _styles.AsReadOnly();

    /// <summary>Document metadata — author, title and the rest.</summary>
    public WordProperties Properties { get; } = new();

    /// <summary>
    /// One line per element or layer the loader could not read and skipped, so a
    /// best-effort load says what it dropped. Empty on a document created here.
    /// </summary>
    public List<string> LoadIssues { get; } = new();

    /// <summary>The document-global header content, or <see langword="null"/> if none was set.</summary>
    public WordPageContent? HeaderContent { get; set; }

    /// <summary>The document-global footer content, or <see langword="null"/> if none was set.</summary>
    public WordPageContent? FooterContent { get; set; }

    /// <summary>The page orientation. Default: portrait.</summary>
    public WordPageOrientation PageOrientation { get; set; } = WordPageOrientation.Portrait;

    // --- Page geometry (v7 Phase G) ---
    // All in points, the model's unit convention. Nullable means "the document did not
    // say": the loader leaves them null for a .docx without w:pgSz/w:pgMar, the writers
    // fall back to their own defaults (the DOCX serializer to Letter, the renderers to
    // Word's 1-inch margins), and a loaded document carries the source's geometry through.

    /// <summary>Page width in points (<c>w:pgSz/@w</c>), or null when not stated.</summary>
    public double? PageWidthPt { get; set; }

    /// <summary>Page height in points (<c>w:pgSz/@h</c>), or null when not stated.</summary>
    public double? PageHeightPt { get; set; }

    /// <summary>Top margin in points (<c>w:pgMar/@w:top</c>), or null when not stated.</summary>
    public double? MarginTopPt { get; set; }

    /// <summary>Bottom margin in points (<c>w:pgMar/@bottom</c>), or null when not stated.</summary>
    public double? MarginBottomPt { get; set; }

    /// <summary>Left margin in points (<c>w:pgMar/@left</c>), or null when not stated.</summary>
    public double? MarginLeftPt { get; set; }

    /// <summary>Right margin in points (<c>w:pgMar/@right</c>), or null when not stated.</summary>
    public double? MarginRightPt { get; set; }

    /// <summary>
    /// The header's distance from the page edge in points (<c>w:pgMar/@w:header</c>), or
    /// null when not stated — Word's half inch when nothing states one.
    /// </summary>
    public double? HeaderDistancePt { get; set; }

    /// <summary>
    /// The footer's distance from the page edge in points (<c>w:pgMar/@w:footer</c>), or
    /// null when not stated.
    /// </summary>
    public double? FooterDistancePt { get; set; }

    /// <summary>
    /// The document-global default tab stop in points (<c>w:cols/@w:space</c>), or null
    /// when nothing states one. A section that states its own outranks it.
    /// </summary>
    /// <remarks>
    /// In a single-column section this is the distance every implicit tab lands at —
    /// Word's own half inch, 36 pt, unless the document says otherwise. A writer that
    /// states its own constant instead of the source's moves every tab in the document.
    /// </remarks>
    public double? TabStopDistancePt { get; set; }

    /// <summary>
    /// The document grid's line pitch in points (<c>w:docGrid/@w:linePitch</c>), or null
    /// when nothing states one. A section that states its own outranks it.
    /// </summary>
    /// <remarks>
    /// Word's template default is 18 pt (360 twips); a writer that states its own
    /// constant instead of the source's overrides the grid a snap-to-grid paragraph
    /// lays out on.
    /// </remarks>
    public double? DocGridLinePitchPt { get; set; }

    /// <summary>The watermark configuration, or <see langword="null"/> if none was set.</summary>
    public WordWatermark? Watermark { get; set; }

    // --- Document defaults (w:docDefaults) ---
    // Null means "this model was not loaded from a package", and the DOCX serializer
    // answers with Word's template defaults. A load always states them — an empty
    // w:pPrDefault is a statement of "no default spacing" — so a round-trip cannot
    // hand every paragraph spacing the source never gave it.

    /// <summary>
    /// The document defaults the loaded package stated, or <see langword="null"/> when
    /// the model was created rather than loaded.
    /// </summary>
    public DocumentDefaults? Defaults { get; set; }

    // --- Package part preservation (fidelity round trip) ---
    // The source package's parts that the typed model does not represent — styles,
    // settings, theme, font table, web settings — kept as raw bytes keyed by part
    // name. Non-null only when the model was loaded from a package; a created model
    // leaves the dictionary null. The serializer writes these back verbatim, so a
    // load → save returns the source's own layers instead of FluentDocx's rebuilt
    // ones. Content-only operations (AppendFrom, CloneContent) do not carry these:
    // they describe the package, not the document's flow.

    private Dictionary<string, byte[]>? _packageParts;

    /// <summary>Records a source package part for verbatim write-back. Last write per name wins.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="partName"/> or <paramref name="content"/> is <see langword="null"/>.</exception>
    public void PreservePart(string partName, byte[] content)
    {
        ArgumentNullException.ThrowIfNull(partName);
        ArgumentNullException.ThrowIfNull(content);
        (_packageParts ??= new Dictionary<string, byte[]>(StringComparer.Ordinal))[partName] = content;
    }

    /// <summary>Returns a preserved part when present; <see langword="false"/> for a created model.</summary>
    public bool TryGetPreservedPart(string partName, out byte[]? content)
    {
        if (_packageParts is not null && _packageParts.TryGetValue(partName, out var found))
        {
            content = found;
            return true;
        }

        content = null;
        return false;
    }

    /// <summary>
    /// The path stored by <c>Create(path)</c>, so a later argument-less <c>Save()</c>
    /// knows where to write. <see langword="null"/> when the document was created without one.
    /// </summary>
    public string? OutputPath { get; set; }

    /// <summary>Appends one element, preserving document order.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="element"/> is <see langword="null"/>.</exception>
    public void Add(WordElement element)
    {
        ArgumentNullException.ThrowIfNull(element);
        _elements.Add(element);
    }

    /// <summary>Appends several elements, preserving the order given.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="elements"/> is <see langword="null"/>.</exception>
    public void AddRange(IEnumerable<WordElement> elements)
    {
        ArgumentNullException.ThrowIfNull(elements);
        foreach (var element in elements)
            _elements.Add(element);
    }

    /// <summary>
    /// Replaces this model's elements with <paramref name="elements"/>, in order.
    /// </summary>
    /// <remarks>
    /// The tracked-changes operations rewrite a document rather than append to it, so
    /// they need this rather than <see cref="Add"/>. The sequence is materialised before
    /// the list is cleared, so a caller may pass a lazy one that reads this same model.
    /// </remarks>
    /// <exception cref="ArgumentNullException"><paramref name="elements"/> is <see langword="null"/>.</exception>
    internal void SetElements(IEnumerable<WordElement> elements)
    {
        ArgumentNullException.ThrowIfNull(elements);
        var replacement = elements.ToList();
        _elements.Clear();
        foreach (var element in replacement)
            _elements.Add(element);
    }

    /// <summary>Registers a named style. Last registration per name wins.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="style"/> is <see langword="null"/>.</exception>
    public void DefineStyle(WordStyle style)
    {
        ArgumentNullException.ThrowIfNull(style);
        _styles[style.Name] = style;
    }

    /// <summary>
    /// Appends a copy of every element in <paramref name="other"/> to this model.
    /// </summary>
    /// <remarks>
    /// Only content travels. Styles, properties, header and footer, orientation and the
    /// watermark describe the document rather than its flow, so a merge or a batch render
    /// keeps its own — the template's, not the source's.
    /// </remarks>
    /// <exception cref="ArgumentNullException"><paramref name="other"/> is <see langword="null"/>.</exception>
    public void AppendFrom(DocumentModel other)
    {
        ArgumentNullException.ThrowIfNull(other);
        foreach (var element in other._elements)
            element.ApplyTo(this);
    }

    /// <summary>
    /// A new model holding a copy of this model's elements — the same content-only rule
    /// <see cref="AppendFrom"/> follows, expressed as a clone.
    /// </summary>
    public DocumentModel CloneContent()
    {
        var clone = new DocumentModel();
        clone.AppendFrom(this);
        return clone;
    }
}