using FluentDocx.Abstractions;

namespace FluentDocx.Commands;

/// <summary>
/// Pipeline that chains multiple commands together.
/// Each command's output becomes the next command's input.
/// </summary>
public sealed class CommandPipeline
{
    private readonly List<Func<ICommandContext, DocResult<object?>>> _steps = new();

    /// <summary>
    /// Adds a step to the pipeline.
    /// </summary>
    public CommandPipeline AddStep(Func<ICommandContext, DocResult<object?>> step)
    {
        _steps.Add(step);
        return this;
    }

    /// <summary>
    /// Adds a typed command to the pipeline.
    /// </summary>
    public CommandPipeline AddCommand<T>(ICommand<T> command)
    {
        _steps.Add(ctx =>
        {
            var result = command.Execute(ctx);
            return result.IsSuccess
                ? DocResult<object?>.Success(result.Value)
                : DocResult<object?>.Failure(result.Error!);
        });
        return this;
    }

    /// <summary>
    /// Executes the pipeline and returns the final result.
    /// </summary>
    public DocResult<object?> Execute(ICommandContext context)
    {
        object? current = null;

        for (var i = 0; i < _steps.Count; i++)
        {
            context.CancellationToken.ThrowIfCancellationRequested();
            var result = _steps[i](context);
            if (!result.IsSuccess)
                return DocResult<object?>.Failure(result.Error!);
            current = result.Value;
        }

        return DocResult<object?>.Success(current);
    }
}
