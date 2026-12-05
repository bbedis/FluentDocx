namespace FluentDocx.Abstractions.Validation;

/// <summary>
/// A single validation message describing a check result.
/// </summary>
public sealed class DocValidationMessage
{
    /// <summary>Category of this validation check.</summary>
    public DocValidationCategory Category { get; }

    /// <summary>Severity level.</summary>
    public DocValidationSeverity Severity { get; }

    /// <summary>Human-readable message.</summary>
    public string Message { get; }

    /// <summary>Element path where the issue was found (e.g., "Section 1 / Table 2 / Row 3").</summary>
    public string? Path { get; }

    public DocValidationMessage(DocValidationCategory category, DocValidationSeverity severity, string message, string? path = null)
    {
        Category = category;
        Severity = severity;
        Message = message;
        Path = path;
    }
}
