using System;

namespace FluentDocx.Abstractions;

/// <summary>
/// Base exception for all FluentDocx document operations.
/// Provides a common base for structured error handling.
/// </summary>
public abstract class DocException : Exception
{
    protected DocException(string message) : base(message) { }

    protected DocException(string message, Exception inner) : base(message, inner) { }
}
