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
    /// <summary>The paragraph text (back-compat for single-run paragraphs). Never null.</summary>
    public string Text { get; set; } = string.Empty;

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

    /// <summary>The runs for this paragraph. Populated by WordRunBuilder or single-run from flat properties.</summary>
    internal IReadOnlyList<WordRun> Runs { get; set; } = new List<WordRun>().AsReadOnly();

    internal WordParagraph(string text)
    {
        Text = text;
        // Default: single run built from flat properties — serializer walks Runs always.
        var run = new WordRun(text)
        {
            Bold = false, Italic = false, FontSize = null, FontName = null, Color = null
        };
        Runs = new[] { run }.AsReadOnly();
    }

    /// <summary>Constructs a paragraph pre-built from a WordRunBuilder's runs.</summary>
    internal WordParagraph()
    {
    }
}
