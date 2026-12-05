namespace FluentDocx.Abstractions.Validation;

/// <summary>
/// A single validation rule that checks a document element.
/// </summary>
public interface IDocValidationRule
{
    /// <summary>Human-readable name of this rule.</summary>
    string Name { get; }

    /// <summary>Category this rule belongs to.</summary>
    DocValidationCategory Category { get; }

    /// <summary>Default severity when the rule fails.</summary>
    DocValidationSeverity DefaultSeverity { get; }

    /// <summary>
    /// Validates the document element and yields messages if the rule fails.
    /// </summary>
    /// <param name="element">The element to validate.</param>
    /// <param name="context">Validation context (document, options, etc.).</param>
    /// <returns>Validation messages, or empty if the element passes.</returns>
    IEnumerable<DocValidationMessage> Validate(object element, IDocValidationContext context);
}
