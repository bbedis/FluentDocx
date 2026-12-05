using System.IO;

namespace FluentDocx.Abstractions;

/// <summary>
/// Thrown when a document save operation fails (I/O error, serialization failure).
/// </summary>
public sealed class DocSaveException : DocException
{
    /// <summary>The stream that failed to write, or null if no stream was involved.</summary>
    public Stream? Target { get; }

    public DocSaveException(string message) : base(message) { }

    public DocSaveException(string message, Exception inner) : base(message, inner) { }

    public DocSaveException(string message, Stream? target) : base(message)
    {
        Target = target;
    }

    public DocSaveException(string message, Stream? target, Exception inner) : base(message, inner)
    {
        Target = target;
    }
}
