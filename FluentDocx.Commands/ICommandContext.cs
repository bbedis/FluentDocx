namespace FluentDocx.Commands;

/// <summary>
/// Context passed to commands during execution.
/// Provides shared state (options, callbacks, cancellation) across the command pipeline.
/// </summary>
public interface ICommandContext
{
    /// <summary>Additional options for this command execution.</summary>
    System.Collections.Generic.IDictionary<string, object?> Options { get; }

    /// <summary>Cancellation token for long-running operations.</summary>
    System.Threading.CancellationToken CancellationToken { get; }

    /// <summary>
    /// Gets an option value by key, with a default fallback.
    /// </summary>
    T? GetOption<T>(string key, T? defaultValue = default);
}

/// <summary>
/// Default implementation of <see cref="ICommandContext"/>.
/// </summary>
public sealed class CommandContext : ICommandContext
{
    /// <inheritdoc />
    public System.Collections.Generic.IDictionary<string, object?> Options { get; }

    /// <inheritdoc />
    public System.Threading.CancellationToken CancellationToken { get; }

    /// <summary>
    /// Creates a new command context.
    /// </summary>
    public CommandContext(
        System.Collections.Generic.IDictionary<string, object?>? options = null,
        System.Threading.CancellationToken cancellationToken = default)
    {
        Options = options ?? new System.Collections.Generic.Dictionary<string, object?>();
        CancellationToken = cancellationToken;
    }

    /// <inheritdoc />
    public T? GetOption<T>(string key, T? defaultValue = default)
    {
        if (Options.TryGetValue(key, out var value) && value is T typed)
            return typed;
        return defaultValue;
    }
}
