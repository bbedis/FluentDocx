namespace FluentDocx.Events;

/// <summary>
/// Base class for all document events.
/// Events are immutable snapshots of document state changes.
/// </summary>
public abstract class DocumentEvent
{
    /// <summary>When the event occurred (UTC).</summary>
    public System.DateTimeOffset Timestamp { get; }

    /// <summary>Unique event ID.</summary>
    public string EventId { get; }

    protected DocumentEvent()
    {
        Timestamp = System.DateTimeOffset.UtcNow;
        EventId = System.Guid.NewGuid().ToString("N");
    }

    /// <summary>The event type name.</summary>
    public abstract string EventType { get; }
}
