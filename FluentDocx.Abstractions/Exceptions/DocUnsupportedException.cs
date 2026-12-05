namespace FluentDocx.Abstractions;

/// <summary>
/// Thrown when a requested feature or format is not supported.
/// </summary>
public sealed class DocUnsupportedException : DocException
{
    /// <summary>The unsupported feature or format name.</summary>
    public string Feature { get; }

    public DocUnsupportedException(string feature)
        : base($"Unsupported feature or format: {feature}")
    {
        Feature = feature;
    }

    public DocUnsupportedException(string feature, Exception inner)
        : base($"Unsupported feature or format: {feature}", inner)
    {
        Feature = feature;
    }
}
