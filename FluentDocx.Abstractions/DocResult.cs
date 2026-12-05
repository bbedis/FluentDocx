namespace FluentDocx.Abstractions;

/// <summary>
/// Represents the result of a document operation without throwing exceptions.
/// Follows the Result pattern for non-throwing error handling (Command + Strategy patterns).
/// </summary>
/// <typeparam name="T">The type of successful result.</typeparam>
public sealed class DocResult<T>
{
    /// <summary>Whether the operation succeeded.</summary>
    public bool IsSuccess { get; }

    /// <summary>The result value, or default(T) if failed.</summary>
    public T Value { get; }

    /// <summary>Error message, or null if succeeded.</summary>
    public string? Error { get; }

    private DocResult(T value, string? error)
    {
        IsSuccess = error is null;
        Value = value;
        Error = error;
    }

    /// <summary>Creates a successful result.</summary>
    public static DocResult<T> Success(T value) => new(value, null);

    /// <summary>Creates a failed result.</summary>
    public static DocResult<T> Failure(string error) => new(default!, error);

    /// <summary>Implicit conversion from a success value.</summary>
    public static implicit operator DocResult<T>(T value) => Success(value);

    /// <summary>Chains another operation if this result is successful.</summary>
    public DocResult<TResult> Bind<TResult>(Func<T, DocResult<TResult>> selector)
    {
        if (!IsSuccess)
            return DocResult<TResult>.Failure(Error!);
        return selector(Value);
    }

    /// <summary>Chains another operation if this result is successful (value ignored).</summary>
    public DocResult<T> Then(Action<T> action)
    {
        if (IsSuccess)
            action(Value);
        return this;
    }
}

/// <summary>
/// Non-generic result for operations that don't return a value.
/// </summary>
public sealed class DocResult
{
    /// <summary>Whether the operation succeeded.</summary>
    public bool IsSuccess { get; }

    /// <summary>Error message, or null if succeeded.</summary>
    public string? Error { get; }

    private DocResult(bool success, string? error)
    {
        IsSuccess = success;
        Error = error;
    }

    /// <summary>Creates a successful result.</summary>
    public static DocResult Success() => new(true, null);

    /// <summary>Creates a failed result.</summary>
    public static DocResult Failure(string error) => new(false, error);
}
