using System.IO;

namespace FluentDocx.Abstractions;

/// <summary>
/// Thrown when a document load operation fails (corrupt file, unsupported format, I/O error).
/// </summary>
public sealed class DocLoadException : DocException
{
    /// <summary>The stream that failed to load, or null if no stream was involved.</summary>
    public Stream? SourceStream { get; }

    public DocLoadException(string message) : base(message) { }

    public DocLoadException(string message, Exception inner) : base(message, inner) { }

    public DocLoadException(string message, Stream? source) : base(message)
    {
        SourceStream = source;
    }

    public DocLoadException(string message, Stream? source, Exception inner) : base(message, inner)
    {
        SourceStream = source;
    }
}
