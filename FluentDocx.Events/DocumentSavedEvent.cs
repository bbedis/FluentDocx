namespace FluentDocx.Events;

/// <summary>
/// Fired when a document is saved to a file or stream.
/// </summary>
public sealed class DocumentSavedEvent : DocumentEvent
{
    /// <inheritdoc />
    public override string EventType => "DocumentSaved";

    /// <summary>Path or stream identifier of the saved document.</summary>
    public string Target { get; }

    /// <summary>Output format (docx, pdf, etc.).</summary>
    public string Format { get; }

    /// <summary>Elapsed save time in milliseconds.</summary>
    public long SaveTimeMs { get; }

    public DocumentSavedEvent(string target, string format, long saveTimeMs)
    {
        Target = target;
        Format = format;
        SaveTimeMs = saveTimeMs;
    }
}
