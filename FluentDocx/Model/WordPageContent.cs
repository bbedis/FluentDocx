namespace FluentDocx.Model;

/// <summary>
/// The alignment of a document-global header or footer. Internal: it is part of the
/// content model that stays out of the public surface (the builder sets it, the
/// serializers read it).
/// </summary>
internal enum PageContentAlignment
{
    Left,
    Center,
    Right,
}

/// <summary>
/// One item of a header/footer: either a literal text span or a page-number field.
/// Internal content model; the public surface is <see cref="WordPageContentBuilder"/>.
/// </summary>
internal abstract record WordPageContentItem
{
}

/// <summary>A literal text span. <see cref="Text"/> is never null (empty is valid).</summary>
internal sealed record WordTextItem(string Text) : WordPageContentItem;

/// <summary>A page-number field (<see cref="Kind"/> is a <see cref="WordFieldKind"/>).</summary>
internal sealed record WordFieldItem(WordFieldKind Kind) : WordPageContentItem;

/// <summary>
/// The content of a document-global header or footer: a single alignment plus an ordered
/// sequence of text spans and page-number fields. Internal content model consumed by both
/// serializers; produced by <see cref="WordPageContentBuilder"/>.
/// </summary>
internal sealed class WordPageContent
{
    public WordPageContent(PageContentAlignment alignment, IReadOnlyList<WordPageContentItem> items)
    {
        Alignment = alignment;
        Items = items.ToList();
    }

    /// <summary>The alignment applied to the whole header/footer. Defaults to left.</summary>
    public PageContentAlignment Alignment { get; }

    /// <summary>The text spans and fields, in order. Mutable so redaction can replace a span.</summary>
    internal List<WordPageContentItem> Items { get; }
}
