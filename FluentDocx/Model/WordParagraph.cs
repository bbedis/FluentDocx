namespace FluentDocx.Model;

/// <summary>
/// A paragraph of text. A heading is simply a paragraph whose
/// <see cref="HeadingLevel"/> is set.
///
/// <para>
/// Formatting is expressed through settable properties. When configuring a
/// paragraph through <c>WordDocument.AddParagraph(Action&lt;WordParagraph&gt;)</c>
/// the lambda sets these properties, e.g.
/// <c>AddParagraph(p =&gt; { p.Text = "Title"; p.Bold = true; p.FontSize = 14; })</c>.
/// </para>
/// <para>
/// For multi-run paragraphs use <c>WordDocument.AddParagraph(Action&lt;WordRunBuilder&gt;)</c>
/// with per-span formatting.
/// </para>
/// </summary>
public sealed class WordParagraph : WordElement
{
    /// <inheritdoc/>
    internal override void Accept(IElementVisitor visitor, IRenderTarget? target) => visitor.Visit(this, target);

    /// <inheritdoc/>
    /// <remarks>
    /// Every run is copied, with its own formatting. This used to build the clone from
    /// <see cref="Text"/> — the first run — which silently dropped every later run of a
    /// multi-run paragraph, and with it the tokens and formatting a merge or a template
    /// block was meant to carry across.
    /// </remarks>
    internal override void ApplyTo(DocumentModel target)
    {
        var p = new WordParagraph();
        foreach (var run in _runs)
            p.AddRun(run.CloneWithFormatting());

        p.Bold = Bold;
        p.Italic = Italic;
        p.HeadingLevel = HeadingLevel;
        p.FontSize = FontSize;
        p.FontName = FontName;
        p.MarkFontName = MarkFontName;
        p.MarkFontSizePt = MarkFontSizePt;
        p.MarkFontSizeCs = MarkFontSizeCs;
        p.MarkLanguage = MarkLanguage;
        p.MarkBold = MarkBold;
        p.MarkItalic = MarkItalic;
        p.MarkColor = MarkColor;
        p.MarkUnderline = MarkUnderline;
        p.MarkBoldComplexScript = MarkBoldComplexScript;
        p.MarkItalicComplexScript = MarkItalicComplexScript;
        p.Alignment = Alignment;
        p.SpacingBefore = SpacingBefore;
        p.SpacingAfter = SpacingAfter;
        p.StyleName = StyleName;
        p.Color = Color;
        p.Underline = Underline;
        p.Strike = Strike;
        p.VerticalText = VerticalText;
        p.Highlight = Highlight;
        p.CharacterSpacing = CharacterSpacing;
        p.UnderlineStyle = UnderlineStyle;
        p.AllCaps = AllCaps;
        p.SmallCaps = SmallCaps;
        p.DoubleStrike = DoubleStrike;
        p.Emboss = Emboss;
        p.Imprint = Imprint;
        p.Hidden = Hidden;
        p.WebHidden = WebHidden;
        p.NoProof = NoProof;
        p.Outline = Outline;
        p.Shadow = Shadow;
        p.RightToLeft = RightToLeft;
        p.ComplexScript = ComplexScript;
        p.SpecVanish = SpecVanish;
        p.SnapToGrid = SnapToGrid;
        p.LineSpacing = LineSpacing;
        p.LineSpacingRule = LineSpacingRule;
        p.LeftIndent = LeftIndent;
        p.RightIndent = RightIndent;
        p.FirstLineIndent = FirstLineIndent;
        p.HangingIndent = HangingIndent;
        foreach (var stop in TabStops)
            p.TabStops.Add(new WordTabStop(stop.Position, stop.Alignment));
        p.KeepWithNext = KeepWithNext;
        p.KeepLines = KeepLines;
        p.PageBreakBefore = PageBreakBefore;
        p.WidowControl = WidowControl;
        foreach (var (side, border) in _borders)
            p.BorderSides[side] = border;
        target.Add(p);
    }

    /// <summary>The paragraph text (back-compat for single-run paragraphs). Never null.</summary>
    public string Text
    {
        get => _runs.Count > 0 ? _runs[0].Text : _text;
        set
        {
            _text = value ?? string.Empty;
            if (_runs.Count > 0) _runs[0].Text = _text;
        }
    }

    /// <summary>
    /// The paragraph's whole text, every run joined. Unlike <see cref="Text"/> this reads
    /// the same regardless of how the text is fragmented across runs — which is what a
    /// caller matching on text needs.
    /// </summary>
    public string FullText => _runs.Count > 0
        ? string.Concat(_runs.Select(r => r.Text))
        : _text;

    private string _text = string.Empty;

    /// <summary>
    /// The heading level when this paragraph is a heading (<c>1..9</c>), or
    /// <see langword="null"/> for a body paragraph.
    /// </summary>
    public int? HeadingLevel { get; set; }

    /// <summary>Whether the paragraph text is bold.</summary>
    public bool Bold { get; set; }

    /// <summary>Whether the paragraph text is italic.</summary>
    public bool Italic { get; set; }

    /// <summary>Font size in points, when set explicitly.</summary>
    public double? FontSize { get; set; }

    /// <summary>Font family name, when set explicitly.</summary>
    public string? FontName { get; set; }

    /// <summary>
    /// The face name the paragraph mark states in <c>w:pPr/w:rPr</c>, or
    /// <see langword="null"/>. An empty line and a break's mark line stand at this
    /// face's line height — the way Word shows them — when it is stated.
    /// </summary>
    public string? MarkFontName { get; set; }

    /// <summary>
    /// The size the paragraph mark states in <c>w:pPr/w:rPr w:sz</c>, in points, or
    /// <see langword="null"/>. Reads with <see cref="MarkFontName"/>.
    /// </summary>
    public double? MarkFontSizePt { get; set; }

    /// <summary>
    /// The complex-script size the paragraph mark states in <c>w:pPr/w:rPr w:szCs</c>,
    /// in points, or <see langword="null"/>. Read at load and written back, so a
    /// document that states one keeps it.
    /// </summary>
    public double? MarkFontSizeCs { get; set; }

    /// <summary>
    /// The proofing language the paragraph mark states in <c>w:pPr/w:rPr w:lang</c>
    /// (e.g. <c>en-US</c>), or <see langword="null"/>. Read at load and written back.
    /// </summary>
    public string? MarkLanguage { get; set; }

    /// <summary>
    /// The weight the paragraph mark states in <c>w:pPr/w:rPr w:b</c>, or
    /// <see langword="null"/> when it stated none. Reads with
    /// <see cref="MarkFontName"/>.
    /// </summary>
    /// <remarks>
    /// The mark's <c>w:rPr</c> is a full run-property block, not only a face and a size:
    /// it carries the weight, the colour and the underline of the pilcrow too. Reading
    /// the four and dropping the rest lost a statement on every paragraph of a document
    /// Word had formatted that way.
    /// </remarks>
    public bool? MarkBold { get; set; }

    /// <summary>
    /// The slant the paragraph mark states in <c>w:pPr/w:rPr w:i</c>, or
    /// <see langword="null"/>. Reads with <see cref="MarkBold"/>.
    /// </summary>
    public bool? MarkItalic { get; set; }

    /// <summary>
    /// The colour the paragraph mark states in <c>w:pPr/w:rPr w:color</c>, or
    /// <see langword="null"/>. Reads with <see cref="MarkBold"/>.
    /// </summary>
    public WordColor? MarkColor { get; set; }

    /// <summary>
    /// The underline the paragraph mark states in <c>w:pPr/w:rPr w:u</c>, or
    /// <see langword="null"/>. Reads with <see cref="MarkBold"/>.
    /// </summary>
    public WordUnderline? MarkUnderline { get; set; }

    /// <summary>
    /// The complex-script weight the paragraph mark states in <c>w:pPr/w:rPr w:bCs</c>,
    /// or <see langword="null"/>. Reads with <see cref="MarkBold"/>.
    /// </summary>
    public bool? MarkBoldComplexScript { get; set; }

    /// <summary>
    /// The complex-script slant the paragraph mark states in <c>w:pPr/w:rPr w:iCs</c>,
    /// or <see langword="null"/>. Reads with <see cref="MarkBold"/>.
    /// </summary>
    public bool? MarkItalicComplexScript { get; set; }

    /// <summary>Paragraph text alignment (DOCX w:jc / PDF alignment). Default is Left.</summary>
    public WordAlignment? Alignment { get; set; }

    /// <summary>Spacing before the paragraph in points.</summary>
    public double? SpacingBefore { get; set; }

    /// <summary>Spacing after the paragraph in points.</summary>
    public double? SpacingAfter { get; set; }

    /// <summary>Named style reference (DOCX w:pStyle / PDF inline resolution).</summary>
    public string? StyleName { get; set; }

    /// <summary>Text color for this paragraph (applied to all runs). null = default/black.</summary>
    public WordColor? Color { get; set; }

    /// <summary>Whether the paragraph text is underlined. A run that said otherwise wins.</summary>
    public bool Underline { get; set; }

    /// <summary>Whether the paragraph text is struck through. A run that said otherwise wins.</summary>
    public bool Strike { get; set; }

    /// <summary>
    /// Where the text sits relative to the line (sub/superscript).
    /// <see langword="null"/> means the paragraph did not say.
    /// </summary>
    public WordVerticalTextAlignment? VerticalText { get; set; }

    /// <summary>The highlight colour for this paragraph. <see langword="null"/> means no highlight.</summary>
    public WordHighlight? Highlight { get; set; }

    /// <summary>
    /// Character spacing (letter tracking) in points for this paragraph.
    /// <see langword="null"/> means the paragraph did not say.
    /// </summary>
    public double? CharacterSpacing { get; set; }

    /// <summary>
    /// The underline style, refining <see cref="Underline"/>.
    /// <see langword="null"/> means the paragraph did not say.
    /// </summary>
    public WordUnderline? UnderlineStyle { get; set; }

    // --- Run decorations (D4.1), the paragraph-level baseline a run refines ---

    /// <summary>Whether the paragraph text is all capitals.</summary>
    public bool? AllCaps { get; set; }

    /// <summary>Whether the paragraph text is small capitals.</summary>
    public bool? SmallCaps { get; set; }

    /// <summary>Whether the paragraph text is double-struck.</summary>
    public bool? DoubleStrike { get; set; }

    /// <summary>Whether the paragraph text is embossed.</summary>
    public bool? Emboss { get; set; }

    /// <summary>Whether the paragraph text is imprinted.</summary>
    public bool? Imprint { get; set; }

    /// <summary>Whether the paragraph text is hidden.</summary>
    public bool? Hidden { get; set; }

    /// <summary>Whether the paragraph text is hidden on the web.</summary>
    public bool? WebHidden { get; set; }

    /// <summary>Whether spell-check is off for the paragraph text.</summary>
    public bool? NoProof { get; set; }

    /// <summary>Whether the paragraph text is drawn as an outline.</summary>
    public bool? Outline { get; set; }

    /// <summary>Whether the paragraph text is shadowed.</summary>
    public bool? Shadow { get; set; }

    /// <summary>Whether the paragraph text runs right-to-left.</summary>
    public bool? RightToLeft { get; set; }

    /// <summary>Whether the paragraph text is complex-script.</summary>
    public bool? ComplexScript { get; set; }

    /// <summary>Whether the paragraph text never prints.</summary>
    public bool? SpecVanish { get; set; }

    /// <summary>Whether the paragraph text snaps to the document grid.</summary>
    public bool? SnapToGrid { get; set; }

    /// <summary>
    /// Line spacing — <c>1.5</c> is one and a half under the default
    /// (<see cref="WordLineSpacingRule.Multiple"/>) reading, a height in points
    /// under <see cref="WordLineSpacingRule.Exactly"/> /
    /// <see cref="WordLineSpacingRule.AtLeast"/>. Emitted as <c>w:spacing
    /// w:line</c>. <see langword="null"/> means the paragraph did not say.
    /// </summary>
    /// <remarks>
    /// The unit of this value depends on <see cref="LineSpacingRule"/> — see that
    /// property for the dual meaning, which python-docx's <c>line_spacing</c>
    /// carries too.
    /// </remarks>
    public double? LineSpacing { get; set; }

    /// <summary>
    /// How <see cref="LineSpacing"/> is read — a multiple of single spacing, or
    /// an exact / minimum height. <see langword="null"/> means the multiple
    /// reading D3.2 shipped.
    /// </summary>
    public WordLineSpacingRule? LineSpacingRule { get; set; }

    /// <summary>
    /// The space left before the paragraph text, in points. Emitted as
    /// <c>w:ind w:left</c>. <see langword="null"/> means no indent.
    /// </summary>
    public double? LeftIndent
    {
        get => _leftIndent;
        set => _leftIndent = value;
    }

    private double? _leftIndent;

    /// <summary>
    /// The space right of the paragraph text, in points. Emitted as
    /// <c>w:ind w:right</c>. Unlike the first-line / hanging counterparts, this
    /// is independent of <see cref="LeftIndent"/> — both sides can be stated at
    /// once. <see langword="null"/> means no indent.
    /// </summary>
    public double? RightIndent
    {
        get => _rightIndent;
        set => _rightIndent = value;
    }

    private double? _rightIndent;

    /// <summary>
    /// How far the paragraph's first line is indented past
    /// <see cref="LeftIndent"/>, in points. A first-line indent and a hanging
    /// indent are counterparts: setting one clears the other, because OOXML's
    /// <c>w:ind</c> carries one or the other, never both.
    /// </summary>
    public double? FirstLineIndent
    {
        get => _firstLineIndent;
        set
        {
            _firstLineIndent = value;
            if (value.HasValue) _hangingIndent = null;
        }
    }

    private double? _firstLineIndent;

    /// <summary>
    /// How far the paragraph's first line hangs back past
    /// <see cref="LeftIndent"/>, in points — a bullet's hanging indent. Setting
    /// it clears <see cref="FirstLineIndent"/>, the two being counterparts.
    /// </summary>
    public double? HangingIndent
    {
        get => _hangingIndent;
        set
        {
            _hangingIndent = value;
            if (value.HasValue) _firstLineIndent = null;
        }
    }

    private double? _hangingIndent;

    /// <summary>
    /// The paragraph's tab stops, in order. A literal <c>'\t'</c> in run text
    /// advances to the next stop; a stop's position is in points.
    /// </summary>
    public IList<WordTabStop> TabStops => _tabStops;

    private readonly List<WordTabStop> _tabStops = new();

    /// <summary>
    /// Whether the paragraph stays on the same page as the next one
    /// (<c>w:keepNext</c>). Default <see langword="false"/> — Word's own default.
    /// </summary>
    public bool KeepWithNext { get; set; }

    /// <summary>
    /// Whether the paragraph's lines stay together on one page
    /// (<c>w:keepLines</c>). Default <see langword="false"/>.
    /// </summary>
    public bool KeepLines { get; set; }

    /// <summary>
    /// Whether the paragraph starts on a new page (<c>w:pageBreakBefore</c>).
    /// Default <see langword="false"/>.
    /// </summary>
    public bool PageBreakBefore { get; set; }

    /// <summary>
    /// Whether Word may orphan a line of this paragraph at a page boundary
    /// (<c>w:widowControl</c>). Word's default is on; setting this
    /// <see langword="true"/> states it explicitly, and leaving it
    /// <see langword="false"/> emits nothing — the reader's default answers.
    /// </summary>
    public bool WidowControl { get; set; }

    /// <summary>
    /// The lines this paragraph draws around itself, keyed by side
    /// (<c>w:pBdr</c>). A document separates its sections with a bottom border on an
    /// otherwise empty paragraph rather than with a <see cref="WordRule"/> element, so
    /// the side has to survive the load or the divider is gone on the re-save.
    /// </summary>
    /// <remarks>
    /// Internal, as on a table and a cell: a side's border is a detail of how the
    /// paragraph is drawn, not a thing a caller holds.
    /// <see cref="Borders(WordBorderSide, WordBorder, WordColor)"/> is how a caller
    /// states one.
    /// </remarks>
    internal IDictionary<WordBorderSide, SideBorder> BorderSides => _borders;

    private readonly Dictionary<WordBorderSide, SideBorder> _borders = new();

    /// <summary>
    /// Draws a line on one side of the paragraph (<c>w:pBdr</c>).
    /// </summary>
    /// <param name="side">The side to draw.</param>
    /// <param name="style">The line style. <see cref="WordBorder.None"/> clears the side.</param>
    /// <param name="color">The line's colour, or <see langword="null"/> for black.</param>
    /// <returns>This paragraph, for chaining.</returns>
    public WordParagraph Borders(WordBorderSide side, WordBorder style, WordColor? color = null)
    {
        _borders[side] = new SideBorder(style, color);
        return this;
    }

    private readonly List<WordRun> _runs = new();

    /// <summary>The runs for this paragraph. Populated by WordRunBuilder or single-run from flat properties.</summary>
    internal IReadOnlyList<WordRun> Runs => _runs.AsReadOnly();

    /// <summary>
    /// Replaces every occurrence of <paramref name="token"/> with
    /// <paramref name="replacement"/>, across whatever runs the text happens to be split
    /// into. A <see langword="null"/> replacement removes the token.
    /// </summary>
    /// <remarks>
    /// <para>
    /// A paragraph is a sequence of runs and a <c>.docx</c> writer is free to fragment text
    /// across as many <c>&lt;w:r&gt;</c> elements as it likes, so a token can arrive split in
    /// two. This joins the runs, substitutes, then hands the text back out across the original
    /// spans — which is what makes replacement work wherever the fragmentation happened to
    /// land.
    /// </para>
    /// <para>
    /// Only run text changes. Formatting stays on the run it was on, so a token inside a bold
    /// span is replaced by bold text and the surrounding runs keep their own formatting.
    /// </para>
    /// </remarks>
    /// <exception cref="ArgumentNullException"><paramref name="token"/> is <see langword="null"/>.</exception>
    public void ReplaceText(string token, string? replacement)
    {
        ArgumentNullException.ThrowIfNull(token);
        var value = replacement ?? string.Empty;

        // A paragraph's Text is its first run, so a single-run paragraph also sees the
        // substitution through the property — keep both views of the text in step.
        if (!string.IsNullOrEmpty(Text) && Text.Contains(token))
            Text = Text.Replace(token, value);

        ReplaceAcrossRuns(token, value);
    }

    /// <summary>
    /// Substitutes within this paragraph's runs, then redistributes the substituted text back
    /// across the same spans, proportionally.
    /// </summary>
    private void ReplaceAcrossRuns(string token, string replacement)
    {
        var runs = _runs.ToList();
        var combined = string.Concat(runs.Select(r => r.Text));
        if (!combined.Contains(token))
            return;

        var replaced = combined.Replace(token, replacement);

        var index = 0;
        foreach (var run in runs)
        {
            var span = Math.Min(replaced.Length - index, run.Text.Length);
            if (span > 0)
            {
                run.Text = replaced.Substring(index, span);
                index += span;
            }
            else
            {
                run.Text = string.Empty;
            }
        }

        // A substitution can lengthen the text past what the original spans covered;
        // whatever is left over belongs to the last run.
        if (index < replaced.Length && runs.Count > 0)
            runs[runs.Count - 1].Text += replaced.Substring(index);
    }

    /// <summary>
    /// Collapses the flat formatting properties into a single run, for a paragraph built
    /// through <c>AddParagraph(p =&gt; { p.Text = "…"; p.Bold = true; })</c>. A paragraph
    /// whose runs already came from a builder is left as it is.
    /// </summary>
    internal void CollapseFlatFormatting()
    {
        var hasFlatFormatting =
            Bold || Italic || Underline || Strike || FontSize.HasValue ||
            VerticalText.HasValue || Highlight.HasValue || CharacterSpacing.HasValue ||
            !string.IsNullOrEmpty(FontName) || !string.IsNullOrEmpty(Text);
        if (!hasFlatFormatting)
            return;

        _runs.Clear();
        _runs.Add(new WordRun(Text)
        {
            Bold = Bold,
            Italic = Italic,
            FontSize = FontSize,
            FontName = FontName,
        });
    }

    /// <summary>Constructs a paragraph from text.</summary>
    /// <remarks>
    /// The run is created <em>unformatted</em> — it does not claim "not bold". Setting
    /// <see cref="Bold"/> and friends afterwards has to reach the run, and a run that had
    /// already said <c>false</c> would shadow the paragraph's answer.
    /// </remarks>
    public WordParagraph(string text)
    {
        _text = text ?? string.Empty;
        _runs.Add(new WordRun(_text));
    }

    /// <summary>Constructs a paragraph pre-built from a WordRunBuilder's runs.</summary>
    public WordParagraph()
    {
    }

    /// <summary>
    /// Builds a paragraph whose runs are configured by <paramref name="configure"/>.
    /// </summary>
    /// <remarks>
    /// <para>
    /// <see cref="WordDocument.AddParagraph(Action{WordRunBuilder})"/> covers a document;
    /// this covers an <em>element</em>. A layout that accumulates <see cref="WordElement"/>s
    /// had no way to make a paragraph with more than one run, because <c>WordRun</c> is
    /// internal and nothing public attached one to a paragraph.
    /// </para>
    /// <para>
    /// Formatting is configured before the <see cref="WordRunBuilder.Text(string)"/> call it
    /// applies to and resets after it, so each run states what it needs:
    /// <c>FromRuns(r =&gt; r.Bold().FontSize(26).Text("First ")
    /// .FontSize(26).Text("Last"))</c>.
    /// </para>
    /// </remarks>
    /// <exception cref="ArgumentNullException"><paramref name="configure"/> is <see langword="null"/>.</exception>
    public static WordParagraph FromRuns(Action<WordRunBuilder> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);

        var builder = new WordRunBuilder();
        configure(builder);

        var paragraph = new WordParagraph();
        builder.BuildInto(paragraph);
        return paragraph;
    }

    internal void EnsureRun()
    {
        if (_runs.Count == 0)
        {
            _runs.Add(new WordRun(string.Empty));
        }
    }

    /// <summary>Adds a run to this paragraph (for multi-run builder support).</summary>
    internal void AddRun(WordRun run) => _runs.Add(run);

    /// <summary>Sets the complete list of runs (used internally by Replace and builders).</summary>
    internal void SetRuns(IEnumerable<WordRun> runs)
    {
        _runs.Clear();
        foreach (var r in runs) _runs.Add(r);
    }
}
