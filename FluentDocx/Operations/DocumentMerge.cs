using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Operations;

/// <summary>
/// Combines several documents into one.
/// </summary>
/// <remarks>
/// <para>
/// The first document is the base and the rest are appended to it in order. Only content
/// travels — styles, properties and page content stay with each document — which is the
/// same rule <see cref="DocumentModel.AppendFrom"/> follows.
/// </para>
/// <para>
/// This used to live inside <see cref="WordDocument"/>, next to the fluent surface it
/// never belonged to. The document keeps the public entry points and delegates.
/// </para>
/// </remarks>
internal static class DocumentMerge
{
    /// <summary>Loads each path in turn and appends them to the first.</summary>
    /// <exception cref="ArgumentException">No paths were given.</exception>
    public static WordDocument Merge(EngineOptions options, string[] paths)
    {
        ArgumentNullException.ThrowIfNull(paths);
        if (paths.Length == 0)
            throw new ArgumentException("At least one path is required.", nameof(paths));

        var result = WordDocument.Load(paths[0], options);
        for (var i = 1; i < paths.Length; i++)
        {
            using var other = WordDocument.Load(paths[i], options);
            result.Append(other);
        }
        return result;
    }

    /// <summary>
    /// Reads every file concurrently, then appends them to the first in order.
    /// </summary>
    /// <exception cref="ArgumentException">No paths were given.</exception>
    public static async Task<WordDocument> MergeAsync(EngineOptions options, string[] paths)
    {
        ArgumentNullException.ThrowIfNull(paths);
        if (paths.Length == 0)
            throw new ArgumentException("At least one path is required.", nameof(paths));

        var tasks = Array.ConvertAll(paths, p => File.ReadAllBytesAsync(p));
        var bytes = await Task.WhenAll(tasks);

        WordDocument result;
        using (var ms = new MemoryStream(bytes[0]))
            result = WordDocument.Load(ms, options);

        for (var i = 1; i < paths.Length; i++)
        {
            using var otherMs = new MemoryStream(bytes[i]);
            using var other = WordDocument.Load(otherMs, options);
            result.Append(other);
        }
        return result;
    }
}