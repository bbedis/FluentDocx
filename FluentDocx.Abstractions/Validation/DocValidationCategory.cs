namespace FluentDocx.Abstractions.Validation;

/// <summary>
/// Categories of document validation checks.
/// </summary>
public enum DocValidationCategory
{
    /// <summary>Structural integrity of the document.</summary>
    Structure = 0,

    /// <summary>Content and formatting checks.</summary>
    Content = 1,

    /// <summary>Size and resource limits.</summary>
    Resources = 2,

    /// <summary>Accessibility compliance (WCAG).</summary>
    Accessibility = 3,

    /// <summary>Security and compliance checks.</summary>
    Security = 4,
}
