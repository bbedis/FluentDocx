namespace FluentDocx.Abstractions;

/// <summary>
/// Contract for managing tracked changes and reviews.
/// </summary>
public interface IReviewManager
{
    /// <summary>Accepts (approves) all tracked changes.</summary>
    void AcceptAll(object document);

    /// <summary>Rejects (declines) all tracked changes.</summary>
    void RejectAll(object document);

    /// <summary>Lists all tracked changes in the document.</summary>
    IReadOnlyList<object> GetChanges(object document);
}
