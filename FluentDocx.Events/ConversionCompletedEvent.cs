namespace FluentDocx.Events;

/// <summary>
/// Fired when a conversion completes (successfully or with error).
/// </summary>
public sealed class ConversionCompletedEvent : DocumentEvent
{
    /// <inheritdoc />
    public override string EventType => "ConversionCompleted";

    /// <summary>Source format.</summary>
    public string SourceFormat { get; }

    /// <summary>Target format.</summary>
    public string TargetFormat { get; }

    /// <summary>Elapsed conversion time in milliseconds.</summary>
    public long ConversionTimeMs { get; }

    /// <summary>Whether the conversion succeeded.</summary>
    public bool Success { get; }

    /// <summary>Error message, or null if succeeded.</summary>
    public string? Error { get; }

    public ConversionCompletedEvent(string sourceFormat, string targetFormat, long conversionTimeMs, bool success, string? error = null)
    {
        SourceFormat = sourceFormat;
        TargetFormat = targetFormat;
        ConversionTimeMs = conversionTimeMs;
        Success = success;
        Error = error;
    }
}
