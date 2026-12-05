namespace FluentDocx.Abstractions;

/// <summary>
/// Thrown when a security operation fails (signature verification, encryption, access denied).
/// </summary>
public sealed class DocSecurityException : DocException
{
    public DocSecurityException(string message) : base(message) { }

    public DocSecurityException(string message, Exception inner) : base(message, inner) { }
}
