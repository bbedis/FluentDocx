namespace FluentDocx.Model;

/// <summary>
/// A list item — either bulleted or numbered. v3 ships flat single-level lists only;
/// a full multi-level <c>numbering.xml</c> engine is deferred.
/// </summary>
public sealed class WordListItem : WordElement
{
    /// <summary>Accepts a visitor for polymorphic dispatch.</summary>
    internal override void Accept(IElementVisitor visitor, IRenderTarget? target) => visitor.Visit(this, target);

    /// <inheritdoc/>
    internal override void ApplyTo(DocumentModel target)
    {
        var copy = new WordListItem(Text, IsNumbered)
        {
            IndentLevel = IndentLevel,
            StyleName = StyleName,
            NumId = NumId,
            MarkerGlyph = MarkerGlyph,
            MarkerFontName = MarkerFontName,
            LeftIndent = LeftIndent,
            HangingIndent = HangingIndent,
            SpacingBefore = SpacingBefore,
            SpacingAfter = SpacingAfter,
            LineSpacing = LineSpacing,
            LineSpacingRule = LineSpacingRule,
            InheritedFontName = InheritedFontName,
            InheritedFontSize = InheritedFontSize,
            MarkFontName = MarkFontName,
            MarkFontSizePt = MarkFontSizePt,
            MarkFontSizeCs = MarkFontSizeCs,
            MarkLanguage = MarkLanguage,
            MarkBold = MarkBold,
            MarkItalic = MarkItalic,
            MarkColor = MarkColor,
            MarkUnderline = MarkUnderline,
            MarkBoldComplexScript = MarkBoldComplexScript,
            MarkItalicComplexScript = MarkItalicComplexScript,
        };
        foreach (var run in _runs)
            copy._runs.Add(run.CloneWithFormatting());
        target.Add(copy);
    }

    private readonly List<WordRun> _runs = new();

    /// <summary>
    /// The item's runs, in order — what its text is <em>written in</em>. Empty for an item
    /// built through <c>AddBullet(text)</c>, whose <see cref="Text"/> is the whole content.
    /// </summary>
    /// <remarks>
    /// A list item is text plus the numbering and the indent; the family, the size and the
    /// weight belong to the runs it came from. Flattening them into one string lost all
    /// three with them, and a bullet loaded from a document that states them came back in
    /// the engine's default face at the engine's default size.
    /// </remarks>
    internal IReadOnlyList<WordRun> Runs => _runs.AsReadOnly();

    /// <summary>
    /// The item's whole text, every run joined. Unlike <see cref="Text"/> this reads the
    /// same regardless of how the text is fragmented across runs.
    /// </summary>
    public string FullText => _runs.Count > 0
        ? string.Concat(_runs.Select(run => run.Text))
        : Text;

    /// <summary>
    /// The family the item's runs inherit when they state none — what the document's
    /// defaults and its style chain say, read at load.
    /// </summary>
    internal string? InheritedFontName { get; set; }

    /// <summary>
    /// The size in points the item's runs inherit when they state none, read at load from
    /// the document's defaults and its style chain.
    /// </summary>
    internal double? InheritedFontSize { get; set; }

    /// <summary>
    /// The item's paragraph mark (<c>w:pPr/w:rPr</c>): the face and size the mark line
    /// stands at, read at load. <see cref="WordParagraph.MarkFontName"/> is the same
    /// statement on a paragraph.
    /// </summary>
    /// <remarks>
    /// A list paragraph whose runs state no size takes its line height from the mark —
    /// Word sizes a line by its tallest content, the mark included. A mark that is not
    /// read hands the line to the document's default face at the default size, which is
    /// a different height, and every list line in the document moves with it.
    /// </remarks>
    internal string? MarkFontName { get; set; }

    /// <summary>The mark's size in points, or <see langword="null"/> when it states none.</summary>
    internal double? MarkFontSizePt { get; set; }

    /// <summary>The mark's complex-script size in points, or <see langword="null"/>.</summary>
    internal double? MarkFontSizeCs { get; set; }

    /// <summary>The mark's proofing language, or <see langword="null"/> when it states none.</summary>
    internal string? MarkLanguage { get; set; }

    /// <summary>The mark's weight, or <see langword="null"/> when it states none.</summary>
    internal bool? MarkBold { get; set; }

    /// <summary>The mark's slant, or <see langword="null"/> when it states none.</summary>
    internal bool? MarkItalic { get; set; }

    /// <summary>The mark's colour, or <see langword="null"/> when it states none.</summary>
    internal WordColor? MarkColor { get; set; }

    /// <summary>The mark's underline, or <see langword="null"/> when it states none.</summary>
    internal WordUnderline? MarkUnderline { get; set; }

    /// <summary>The mark's complex-script weight, or <see langword="null"/>.</summary>
    internal bool? MarkBoldComplexScript { get; set; }

    /// <summary>The mark's complex-script slant, or <see langword="null"/>.</summary>
    internal bool? MarkItalicComplexScript { get; set; }

    /// <summary>Sets the item's runs, replacing whatever it held.</summary>
    /// <param name="runs">The runs, in document order.</param>
    /// <exception cref="ArgumentNullException"><paramref name="runs"/> is null.</exception>
    internal void SetRuns(IEnumerable<WordRun> runs)
    {
        ArgumentNullException.ThrowIfNull(runs);
        _runs.Clear();
        foreach (var run in runs)
            _runs.Add(run);
    }

    /// <summary>
    /// The text content of this list item — settable so <c>AddBullet(item =&gt; …)</c>
    /// and other config callbacks can fill the item from outside the assembly.
    /// </summary>
    public string Text { get; set; }

    /// <summary>True for numbered (false = bullet).</summary>
    public bool IsNumbered { get; }

    /// <summary>
    /// The numbering level the item sits at (<c>w:ilvl</c>): 0 is the outermost level.
    /// A loaded document's deeper levels travel with their indent and their glyph.
    /// </summary>
    public int IndentLevel { get; set; }

    /// <summary>
    /// The style the source paragraph referenced in <c>w:pStyle</c>, read at load. Null
    /// for an item the user adds, and for a document that states its list without one.
    /// </summary>
    /// <remarks>
    /// A list Word writes <em>through a style</em> states its numbering, its spacing and
    /// its indent in that style rather than on the paragraph. Dropping the reference left
    /// all three unapplied on the way back out, so the document reflowed in Word even
    /// though its numbering part survived — the style was the one thing the round trip
    /// lost on every list paragraph.
    /// </remarks>
    public string? StyleName { get; set; }

    /// <summary>
    /// The source document's <c>w:numId</c> for this item, read at load. Set only when
    /// the item arrived from a document; an item the user adds carries null, and a
    /// serializer that must fall back to its own numbering ignores it.
    /// </summary>
    internal int? NumId { get; set; }

    /// <summary>
    /// The marker character the numbering level states in <c>w:lvlText</c>, read at
    /// load — a bullet glyph such as the Symbol bullet or the Courier New circle, or a
    /// numbered level's placeholder. Null when the document states none, and the
    /// renderer falls back to its own bullet.
    /// </summary>
    internal string? MarkerGlyph { get; set; }

    /// <summary>
    /// The family the level's marker states in <c>w:lvlText</c>'s run properties, read
    /// at load, or null when it states none. The renderer draws the marker in this face
    /// when the character is one it can draw, and in the item's own face otherwise.
    /// </summary>
    internal string? MarkerFontName { get; set; }

    /// <summary>
    /// The list's left indent in points, or null for the template's fixed geometry.
    /// Set through <c>AddBullet(item =&gt; …)</c> when a list needs its own numbers.
    /// </summary>
    public double? LeftIndent { get; set; }

    /// <summary>The list's hanging indent in points, or null for the fixed one.</summary>
    public double? HangingIndent { get; set; }

    /// <summary>Space above the item in points; null when the document states none.</summary>
    public double? SpacingBefore { get; set; }

    /// <summary>Space below the item in points; null when the document states none.</summary>
    public double? SpacingAfter { get; set; }

    /// <summary>
    /// The line spacing the document states for this item — a multiple of single spacing
    /// under an auto rule, a height in points under Exactly/AtLeast — or null when nothing
    /// is stated.
    /// </summary>
    public double? LineSpacing { get; set; }

    /// <summary>The line spacing rule stated with <see cref="LineSpacing"/>, or null.</summary>
    public WordLineSpacingRule? LineSpacingRule { get; set; }

    /// <summary>
    /// Substitutes <paramref name="token"/> with <paramref name="replacement"/>, across
    /// whatever runs the text happens to be split into. A <see langword="null"/>
    /// replacement removes the token.
    /// </summary>
    /// <remarks>
    /// The same mechanics as <see cref="WordParagraph.ReplaceText"/>: a writer fragments
    /// text across runs as it likes, so a token can arrive split in two — this joins,
    /// substitutes and hands the text back across the original spans. Only run text
    /// changes; the numbering, the indent and the runs' formatting stay where they were.
    /// </remarks>
    /// <exception cref="ArgumentNullException"><paramref name="token"/> is null.</exception>
    public void ReplaceText(string token, string? replacement)
    {
        ArgumentNullException.ThrowIfNull(token);
        var value = replacement ?? string.Empty;

        if (!string.IsNullOrEmpty(Text) && Text.Contains(token))
            Text = Text.Replace(token, value);

        ReplaceAcrossRuns(token, value);
    }

    /// <summary>
    /// Substitutes within the item's runs, then redistributes the substituted text back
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

    internal WordListItem(string text, bool isNumbered)
    {
        Text = text ?? string.Empty;
        IsNumbered = isNumbered;
    }
}
