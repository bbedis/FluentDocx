namespace FluentDocx.Model;

/// <summary>
/// A table of contents. Emitted as a <c>TOC</c> field so Word builds the entries when
/// the document is opened or updated.
/// </summary>
/// <remarks>
/// <para>
/// The library writes the field, not the entries. Building them needs page numbers, and
/// page numbers need a page-layout engine — which FluentDocx does not have and does not
/// claim to have (§G.3 of the v7 plan). Word fills the field in; until it does, the
/// document carries a placeholder.
/// </para>
/// <para>
/// This is distinct from <see cref="WordFieldKind.Toc"/>, which is a field with a fixed
/// <c>1-3</c> level range. Here the range is the element's own property.
/// </para>
/// </remarks>
public sealed class WordTableOfContents : WordElement
{
    private int _maxLevel = 3;

    /// <inheritdoc/>
    internal override void Accept(IElementVisitor visitor, IRenderTarget? target) => visitor.Visit(this, target);

    /// <inheritdoc/>
    internal override void ApplyTo(DocumentModel target) =>
        target.Add(new WordTableOfContents { MaxLevel = MaxLevel });

    /// <summary>
    /// The highest heading level the table includes, 1 through 9. Default: 3.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">The level is outside 1–9.</exception>
    public int MaxLevel
    {
        get => _maxLevel;
        set => _maxLevel = value is < 1 or > 9
            ? throw new ArgumentOutOfRangeException(
                nameof(MaxLevel), value, "Table of contents level must be between 1 and 9.")
            : value;
    }

    /// <summary>
    /// The text shown until Word updates the field. <see langword="null"/> uses the
    /// default.
    /// </summary>
    public string? Placeholder { get; set; }
}