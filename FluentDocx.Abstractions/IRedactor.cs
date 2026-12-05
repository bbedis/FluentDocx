using System.IO;

namespace FluentDocx.Abstractions;

/// <summary>
/// Contract for redacting (permanently removing) content from documents.
/// </summary>
public interface IRedactor
{
    /// <summary>
    /// Redacts content from source and writes to target.
    /// </summary>
    /// <param name="source">Source document stream.</param>
    /// <param name="target">Output stream for redacted document.</param>
    /// <param name="context">Redaction options (patterns, exact matches, etc.).</param>
    void Redact(Stream source, Stream target, IRedactionContext context);
}

/// <summary>
/// Context for redaction operations.
/// </summary>
public interface IRedactionContext
{
    /// <summary>Exact text strings to redact.</summary>
    IReadOnlyList<string> ExactMatches { get; }

    /// <summary>Regular expression patterns to redact.</summary>
    IReadOnlyList<string> RegexPatterns { get; }
}
