namespace FluentDocx.Model;

/// <summary>
/// A bookmark in a document — a named marker that can be referenced
/// by cross-references, hyperlinks, or navigation.
/// </summary>
public sealed class WordBookmark : WordElement
{
    /// <inheritdoc/>
    internal override void Accept(IElementVisitor visitor, QuestPDF.Infrastructure.IContainer? container) => visitor.Visit(this, container);

    /// <inheritdoc/>
    internal override void ApplyTo(WordDocument target)
    {
        var bookmark = new WordBookmark(Name) { Text = Text };
        target.AddElement(bookmark);
    }

    /// <summary>The bookmark name (unique identifier).</summary>
    public string Name { get; }

    /// <summary>The text content of the bookmarked range.</summary>
    public string Text { get; set; } = string.Empty;

    /// <summary>
    /// Creates a bookmark with the given name.
    /// </summary>
    public WordBookmark(string name)
    {
        Name = name ?? throw new ArgumentNullException(nameof(name));
    }

    /// <summary>Creates a bookmark with name and content.</summary>
    public WordBookmark(string name, string text)
    {
        Name = name ?? throw new ArgumentNullException(nameof(name));
        Text = text ?? string.Empty;
    }
}
