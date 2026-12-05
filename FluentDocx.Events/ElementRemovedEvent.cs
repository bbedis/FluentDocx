namespace FluentDocx.Events;

/// <summary>
/// Fired when an element is removed from a document.
/// </summary>
public sealed class ElementRemovedEvent : DocumentEvent
{
    /// <inheritdoc />
    public override string EventType => "ElementRemoved";

    /// <summary>Element type name that was removed.</summary>
    public string ElementType { get; }

    /// <summary>Total element count in the document after removal.</summary>
    public int ElementCount { get; }

    public ElementRemovedEvent(string elementType, int elementCount)
    {
        ElementType = elementType;
        ElementCount = elementCount;
    }
}
