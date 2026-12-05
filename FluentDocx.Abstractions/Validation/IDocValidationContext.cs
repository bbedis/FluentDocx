namespace FluentDocx.Abstractions.Validation;

/// <summary>
/// Context passed to validation rules, containing document metadata and options.
/// </summary>
public interface IDocValidationContext
{
    /// <summary>Options controlling validation behavior.</summary>
    IDocValidationOptions Options { get; }

    /// <summary>Maximum allowed document size in bytes.</summary>
    long? MaxDocumentSize { get; }

    /// <summary>Maximum allowed number of elements.</summary>
    int? MaxElementCount { get; }
}
