namespace FluentDocx.Model;

/// <summary>
/// Fluent builder for a document-global header or footer. It accumulates a single
/// alignment and an ordered sequence of text spans and page-number fields, then yields an
/// internal <see cref="WordPageContent"/> consumed by both serializers. The content model
/// itself is internal, so the public surface is this builder plus
/// <see cref="WordDocument.Header(Action{WordPageContentBuilder})"/> and
/// <see cref="WordDocument.Footer(Action{WordPageContentBuilder})"/>.
/// </summary>
public sealed class WordPageContentBuilder
{
    internal PageContentAlignment Alignment { get; private set; } = PageContentAlignment.Left;
    internal List<WordPageContentItem> Items { get; } = new();

    /// <summary>Left-aligns the header/footer content (the default when unset).</summary>
    public WordPageContentBuilder AlignLeft()
    {
        Alignment = PageContentAlignment.Left;
        return this;
    }

    /// <summary>Centers the header/footer content.</summary>
    public WordPageContentBuilder AlignCenter()
    {
        Alignment = PageContentAlignment.Center;
        return this;
    }

    /// <summary>Right-aligns the header/footer content.</summary>
    public WordPageContentBuilder AlignRight()
    {
        Alignment = PageContentAlignment.Right;
        return this;
    }

    /// <summary>Appends a literal text span. <c>null</c> becomes an empty span.</summary>
    public WordPageContentBuilder Text(string? text)
    {
        Items.Add(new WordTextItem(text ?? string.Empty));
        return this;
    }

    /// <summary>Appends a <c>PAGE</c> field (the current page number).</summary>
    public WordPageContentBuilder PageNumber()
    {
        Items.Add(new WordFieldItem(WordFieldKind.Page));
        return this;
    }

    /// <summary>Appends a <c>NUMPAGES</c> field (the total number of pages).</summary>
    public WordPageContentBuilder TotalPages()
    {
        Items.Add(new WordFieldItem(WordFieldKind.NumPages));
        return this;
    }

    internal WordPageContent Build() => new(Alignment, Items);
}
