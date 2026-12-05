namespace FluentDocx.Events;

/// <summary>
/// Fired when a document is modified (elements added, removed, or changed).
/// </summary>
public sealed class DocumentChangedEvent : DocumentEvent
{
    /// <inheritdoc />
    public override string EventType => "DocumentChanged";

    /// <summary>What kind of change occurred.</summary>
    public string ChangeType { get; }

    /// <summary>Total element count after the change.</summary>
    public int ElementCount { get; }

    public DocumentChangedEvent(string changeType, int elementCount)
    {
        ChangeType = changeType;
        ElementCount = elementCount;
    }
}
