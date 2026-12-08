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
            LeftIndent = LeftIndent,
            HangingIndent = HangingIndent,
        };
        target.Add(copy);
    }

    /// <summary>
    /// The text content of this list item — settable so <c>AddBullet(item =&gt; …)</c>
    /// and other config callbacks can fill the item from outside the assembly.
    /// </summary>
    public string Text { get; set; }

    /// <summary>True for numbered (false = bullet).</summary>
    public bool IsNumbered { get; }

    /// <summary>
    /// The list's left indent in points, or null for the template's fixed geometry.
    /// Set through <c>AddBullet(item =&gt; …)</c> when a list needs its own numbers.
    /// </summary>
    public double? LeftIndent { get; set; }

    /// <summary>The list's hanging indent in points, or null for the fixed one.</summary>
    public double? HangingIndent { get; set; }

    internal WordListItem(string text, bool isNumbered)
    {
        Text = text ?? string.Empty;
        IsNumbered = isNumbered;
    }
}
