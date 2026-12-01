namespace FluentDocx.Model;

/// <summary>
/// A list item — either bulleted or numbered. v3 ships flat single-level lists only;
/// a full multi-level <c>numbering.xml</c> engine is deferred.
/// </summary>
public sealed class WordListItem : WordElement
{
    /// <summary>Accepts a visitor for polymorphic dispatch.</summary>
    internal override void Accept(IElementVisitor visitor, QuestPDF.Infrastructure.IContainer? container) => visitor.Visit(this, container);

    /// <inheritdoc/>
    internal override void ApplyTo(WordDocument target) =>
        target.AddElement(new WordListItem(Text, IsNumbered));

    /// <summary>The text content of this list item.</summary>
    public string Text { get; internal set; }

    /// <summary>True for numbered (false = bullet).</summary>
    public bool IsNumbered { get; }

    internal WordListItem(string text, bool isNumbered)
    {
        Text = text ?? string.Empty;
        IsNumbered = isNumbered;
    }
}
