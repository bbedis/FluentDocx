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
/// Note: C# does not allow a property and a method to share a name, so per-paragraph
/// formatting is property-based rather than <c>p.Bold()</c> methods; the fluent,
/// chainable API lives at the document level (<c>AddHeading().AddParagraph()...</c>).
/// </para>
/// </summary>
public sealed class WordParagraph : WordElement
{
    /// <summary>The paragraph text. Never null; an empty string yields an empty run.</summary>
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

    internal WordParagraph(string text)
    {
        Text = text;
    }
}
