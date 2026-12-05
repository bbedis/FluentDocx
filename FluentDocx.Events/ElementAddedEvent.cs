namespace FluentDocx.Events;

/// <summary>
/// Fired when an element is added to a document.
/// </summary>
public sealed class ElementAddedEvent : DocumentEvent
{
    /// <inheritdoc />
    public override string EventType => "ElementAdded";

    /// <summary>Element type name (e.g., "WordParagraph", "WordTable").</summary>
    public string ElementType { get; }

    /// <summary>Total element count in the document after addition.</summary>
    public int ElementCount { get; }

    public ElementAddedEvent(string elementType, int elementCount)
    {
        ElementType = elementType;
        ElementCount = elementCount;
    }
}
