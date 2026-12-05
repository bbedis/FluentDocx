namespace FluentDocx.Events;

/// <summary>
/// Fired when a document is loaded from a file or stream.
/// </summary>
public sealed class DocumentLoadedEvent : DocumentEvent
{
    /// <inheritdoc />
    public override string EventType => "DocumentLoaded";

    /// <summary>Path or stream identifier of the loaded document.</summary>
    public string Source { get; }

    /// <summary>Number of elements in the loaded document.</summary>
    public int ElementCount { get; }

    /// <summary>Elapsed load time in milliseconds.</summary>
    public long LoadTimeMs { get; }

    public DocumentLoadedEvent(string source, int elementCount, long loadTimeMs)
    {
        Source = source;
        ElementCount = elementCount;
        LoadTimeMs = loadTimeMs;
    }
}
