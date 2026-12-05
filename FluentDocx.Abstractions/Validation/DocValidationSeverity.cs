namespace FluentDocx.Abstractions.Validation;

/// <summary>
/// Severity levels for validation messages.
/// </summary>
public enum DocValidationSeverity
{
    /// <summary>Informational — not an error.</summary>
    Info = 0,

    /// <summary>Warning — the document may still be usable.</summary>
    Warning = 1,

    /// <summary>Error — the document may be corrupted or unreadable.</summary>
    Error = 2,
}
