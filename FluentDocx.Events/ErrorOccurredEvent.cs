namespace FluentDocx.Events;

/// <summary>
/// Fired when an error occurs during a document operation.
/// </summary>
public sealed class ErrorOccurredEvent : DocumentEvent
{
    /// <inheritdoc />
    public override string EventType => "ErrorOccurred";

    /// <summary>The operation that failed.</summary>
    public string Operation { get; }

    /// <summary>Error message.</summary>
    public string Message { get; }

    /// <summary>Exception details, or null if not available.</summary>
    public string? ExceptionDetails { get; }

    public ErrorOccurredEvent(string operation, string message, string? exceptionDetails = null)
    {
        Operation = operation;
        Message = message;
        ExceptionDetails = exceptionDetails;
    }
}
