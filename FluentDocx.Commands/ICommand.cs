using FluentDocx.Abstractions;

namespace FluentDocx.Commands;

/// <summary>
/// Base interface for all document commands.
/// Follows the Command pattern — each command encapsulates a request as an object.
/// </summary>
/// <typeparam name="TResult">The type of result returned by execution.</typeparam>
public interface ICommand<TResult>
{
    /// <summary>Executes this command and returns the result.</summary>
    DocResult<TResult> Execute(ICommandContext context);
}

/// <summary>
/// Non-generic command interface for operations that don't return a value.
/// </summary>
public interface ICommand
{
    /// <summary>Executes this command.</summary>
    DocResult Execute(ICommandContext context);
}
