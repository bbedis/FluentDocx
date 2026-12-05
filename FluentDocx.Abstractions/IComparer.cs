namespace FluentDocx.Abstractions;

/// <summary>
/// Contract for comparing two documents and producing a diff.
/// </summary>
public interface IComparer
{
    /// <summary>
    /// Compares two documents and returns the differences.
    /// </summary>
    /// <param name="original">The original document.</param>
    /// <param name="modified">The modified document.</param>
    /// <returns>A document representing the differences.</returns>
    DocResult<object> Compare(object original, object modified);
}
