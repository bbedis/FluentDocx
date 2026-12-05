using System.IO;

namespace FluentDocx.Abstractions;

/// <summary>
/// Contract for document operations (merge, split, compare, redact).
/// Follows the Command pattern — each operation is a self-contained command.
/// </summary>
public interface IDocumentOperation
{
    /// <summary>
    /// Executes this operation on the source document.
    /// </summary>
    /// <param name="source">The source document to operate on.</param>
    /// <param name="context">Operation context (options, callbacks, etc.).</param>
    /// <returns>Result of the operation.</returns>
    DocResult<object> Execute(object source, IDocumentOperationContext context);
}

/// <summary>
/// Context passed to document operations.
/// </summary>
public interface IDocumentOperationContext
{
    /// <summary>Additional options for this operation.</summary>
    System.Collections.Generic.IDictionary<string, object?> Options { get; }
}
