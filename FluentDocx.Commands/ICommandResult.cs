using FluentDocx.Abstractions;

namespace FluentDocx.Commands;

/// <summary>
/// Result of a command execution. Wraps <see cref="DocResult{T}"/> with additional metadata.
/// </summary>
/// <typeparam name="TResult">The type of successful result.</typeparam>
public sealed class CommandResult<TResult>
{
    /// <summary>Whether the command succeeded.</summary>
    public bool IsSuccess { get; }

    /// <summary>The result value, or default(TResult) if failed.</summary>
    public TResult? Value { get; }

    /// <summary>Error message, or null if succeeded.</summary>
    public string? Error { get; }

    /// <summary>Elapsed execution time in milliseconds.</summary>
    public long ElapsedMilliseconds { get; }

    /// <summary>Additional metadata from command execution.</summary>
    public System.Collections.Generic.IDictionary<string, object?> Metadata { get; }

    internal CommandResult(DocResult<TResult> result, long elapsedMs)
    {
        IsSuccess = result.IsSuccess;
        Value = result.Value;
        Error = result.Error;
        ElapsedMilliseconds = elapsedMs;
        Metadata = new System.Collections.Generic.Dictionary<string, object?>();
    }

    /// <summary>Creates a successful command result.</summary>
    public static CommandResult<TResult> Success(TResult value, long elapsedMs) =>
        new(DocResult<TResult>.Success(value), elapsedMs);

    /// <summary>Creates a failed command result.</summary>
    public static CommandResult<TResult> Failure(string error, long elapsedMs) =>
        new(DocResult<TResult>.Failure(error), elapsedMs);
}
