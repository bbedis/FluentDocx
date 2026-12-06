namespace FluentDocx.Model;

/// <summary>
/// A structured document tag (<c>w:sdt</c>) — a named region of a document that a form
/// or template can fill in, so the output carries identifiable fields rather than flat
/// text (ISO/IEC 29500-1 §17.5).
/// </summary>
/// <remarks>
/// <para>
/// The tag is the machine-readable name a caller matches on; the alias is the friendly
/// label Word shows. Both travel with the content, which is what makes a generated
/// document fillable rather than a wall of text.
/// </para>
/// <para>
/// This is the plain-text content control. The typed variants — checkbox, drop-down,
/// picture, date — are not modelled: each needs its own property element and content
/// wrapper, and none of them has a consumer yet. Adding one is additive.
/// </para>
/// </remarks>
public sealed class WordContentControl : WordElement
{
    /// <inheritdoc/>
    internal override void Accept(IElementVisitor visitor, IRenderTarget? target) => visitor.Visit(this, target);

    /// <inheritdoc/>
    internal override void ApplyTo(DocumentModel target)
    {
        var clone = new WordContentControl(Tag) { Alias = Alias, Text = Text };
        target.Add(clone);
    }

    /// <summary>The machine-readable name a caller matches on.</summary>
    public string Tag { get; }

    /// <summary>The friendly label Word displays, or <see langword="null"/> for none.</summary>
    public string? Alias { get; set; }

    /// <summary>The text inside the control.</summary>
    public string Text { get; set; } = string.Empty;

    /// <summary>
    /// Creates a content control with the given tag.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="tag"/> is <see langword="null"/>.</exception>
    public WordContentControl(string tag)
    {
        Tag = tag ?? throw new ArgumentNullException(nameof(tag));
    }

    /// <summary>Creates a content control with a tag, an optional alias and initial text.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="tag"/> is <see langword="null"/>.</exception>
    public WordContentControl(string tag, string? alias, string text)
    {
        Tag = tag ?? throw new ArgumentNullException(nameof(tag));
        Alias = alias;
        Text = text ?? string.Empty;
    }
}