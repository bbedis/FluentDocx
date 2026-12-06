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
    internal override void Accept(IElementVisitor visitor, QuestPDF.Infrastructure.IContainer? container) => visitor.Visit(this, container);

    /// <inheritdoc/>
    internal override void ApplyTo(DocumentModel target)
    {
        var p = new WordParagraph(Text);
        p.Bold = Bold;
        p.Italic = Italic;
        p.HeadingLevel = HeadingLevel;
        p.FontSize = FontSize;
        p.FontName = FontName;
        p.Alignment = Alignment;
        p.SpacingBefore = SpacingBefore;
        p.SpacingAfter = SpacingAfter;
        p.StyleName = StyleName;
        p.Color = Color;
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

    private readonly List<WordRun> _runs = new();

    /// <summary>The runs for this paragraph. Populated by WordRunBuilder or single-run from flat properties.</summary>
    internal IReadOnlyList<WordRun> Runs => _runs.AsReadOnly();

    /// <summary>
    /// The live run list. The template layer rewrites run text in place, so it needs the
    /// list itself rather than a read-only view of it.
    /// </summary>
    internal List<WordRun> RunSpans => _runs;

    /// <summary>
    /// Collapses the flat formatting properties into a single run, for a paragraph built
    /// through <c>AddParagraph(p =&gt; { p.Text = "…"; p.Bold = true; })</c>. A paragraph
    /// whose runs already came from a builder is left as it is.
    /// </summary>
    internal void CollapseFlatFormatting()
    {
        var hasFlatFormatting =
            Bold || Italic || FontSize.HasValue ||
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
    public WordParagraph(string text)
    {
        _text = text ?? string.Empty;
        var run = new WordRun(_text)
        {
            Bold = false, Italic = false, FontSize = null, FontName = null, Color = null
        };
        _runs.Add(run);
    }

    /// <summary>Constructs a paragraph pre-built from a WordRunBuilder's runs.</summary>
    public WordParagraph()
    {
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
