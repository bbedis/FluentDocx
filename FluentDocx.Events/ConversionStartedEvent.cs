namespace FluentDocx.Events;

/// <summary>
/// Fired when a conversion starts (e.g., DOCX → PDF).
/// </summary>
public sealed class ConversionStartedEvent : DocumentEvent
{
    /// <inheritdoc />
    public override string EventType => "ConversionStarted";

    /// <summary>Source format (e.g., "docx").</summary>
    public string SourceFormat { get; }

    /// <summary>Target format (e.g., "pdf").</summary>
    public string TargetFormat { get; }

    public ConversionStartedEvent(string sourceFormat, string targetFormat)
    {
        SourceFormat = sourceFormat;
        TargetFormat = targetFormat;
    }
}
