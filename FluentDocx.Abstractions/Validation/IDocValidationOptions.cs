namespace FluentDocx.Abstractions.Validation;

/// <summary>
/// Options controlling validation behavior.
/// </summary>
public interface IDocValidationOptions
{
    /// <summary>Minimum severity level to include in results (default: Info).</summary>
    DocValidationSeverity MinSeverity { get; }

    /// <summary>Whether to include element paths in messages.</summary>
    bool IncludePaths { get; }
}
