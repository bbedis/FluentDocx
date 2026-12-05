namespace FluentDocx.Internal;

/// <summary>
/// GUID generation utilities for creating unique identifiers for Open XML parts.
/// </summary>
internal static class GuidHelper
{
    /// <summary>
    /// Generates a unique GUID string suitable for Open XML part names.
    /// </summary>
    public static string Generate() => Guid.NewGuid().ToString("N");

    /// <summary>
    /// Generates a unique GUID with dashes, suitable for part URIs.
    /// </summary>
    public static string GenerateWithDashes() => Guid.NewGuid().ToString("D");

    /// <summary>
    /// Generates a unique GUID prefix for a part type (e.g., "rId1", "rId2").
    /// </summary>
    private static int _relationIdCounter = 0;
    private static readonly object _lock = new();

    /// <summary>
    /// Generates a unique relation ID (rId1, rId2, ...) for Open XML relationships.
    /// Thread-safe.
    /// </summary>
    public static string GenerateRelationId()
    {
        lock (_lock)
        {
            _relationIdCounter++;
            return $"rId{_relationIdCounter}";
        }
    }

    /// <summary>
    /// Resets the relation ID counter (for testing or re-creating documents).
    /// </summary>
    public static void ResetRelationIdCounter()
    {
        lock (_lock)
            _relationIdCounter = 0;
    }
}
