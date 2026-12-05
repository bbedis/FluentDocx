using System.Collections.Generic;

namespace FluentDocx.Abstractions.Validation;

/// <summary>
/// Collection of validation results for a document.
/// </summary>
public sealed class DocValidationResult
{
    /// <summary>Whether the document passed all checks at the given severity threshold.</summary>
    public bool IsSuccess => Messages.Count(m => m.Severity >= DocValidationSeverity.Error) == 0;

    /// <summary>All validation messages collected during the check.</summary>
    public IReadOnlyList<DocValidationMessage> Messages { get; }

    /// <summary>Number of errors found.</summary>
    public int ErrorCount => Messages.Count(m => m.Severity == DocValidationSeverity.Error);

    /// <summary>Number of warnings found.</summary>
    public int WarningCount => Messages.Count(m => m.Severity == DocValidationSeverity.Warning);

    internal DocValidationResult(IList<DocValidationMessage> messages)
    {
        Messages = messages.AsReadOnly();
    }
}
