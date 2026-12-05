namespace FluentDocx.Events;

/// <summary>
/// Fired when an element is modified in place.
/// </summary>
public sealed class ElementModifiedEvent : DocumentEvent
{
    /// <inheritdoc />
    public override string EventType => "ElementModified";

    /// <summary>Element type name that was modified.</summary>
    public string ElementType { get; }

    /// <summary>What property or aspect was modified.</summary>
    public string ModificationType { get; }

    public ElementModifiedEvent(string elementType, string modificationType)
    {
        ElementType = elementType;
        ModificationType = modificationType;
    }
}
