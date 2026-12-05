using FluentDocx.Abstractions;
using FluentDocx.Model;

namespace FluentDocx.Commands;

/// <summary>
/// Command that merges multiple DOCX documents into one.
/// Uses the <c>WordDocument.Append</c> mechanism for element-level merging.
/// </summary>
public sealed class MergeDocumentsCommand : ICommand<WordDocument>
{
    /// <summary>Paths to the DOCX files to merge.</summary>
    public IReadOnlyList<string> Paths { get; }

    /// <summary>
    /// Creates a new merge command.
    /// </summary>
    /// <param name="paths">Paths to the DOCX files to merge (first is the base document).</param>
    public MergeDocumentsCommand(params string[] paths)
    {
        if (paths == null || paths.Length == 0)
            throw new ArgumentException("At least one path is required.", nameof(paths));
        Paths = paths;
    }

    /// <inheritdoc />
    public DocResult<WordDocument> Execute(ICommandContext context)
    {
        var sw = System.Diagnostics.Stopwatch.StartNew();

        try
        {
            var loader = FluentDocx.Serialization.Serializers.DocxLoader();

            // Load the first document
            var result = WordDocument.Create();
            using (var baseStream = File.OpenRead(Paths[0]))
                loader.Load(result, baseStream);

            // Append remaining documents
            for (var i = 1; i < Paths.Count; i++)
            {
                context.CancellationToken.ThrowIfCancellationRequested();

                using (var otherStream = File.OpenRead(Paths[i]))
                {
                    var otherDoc = WordDocument.Create();
                    loader.Load(otherDoc, otherStream);
                    result.Append(otherDoc);
                }
            }

            sw.Stop();
            return DocResult<WordDocument>.Success(result);
        }
        catch (System.IO.IOException ex)
        {
            sw.Stop();
            return DocResult<WordDocument>.Failure($"I/O error merging documents: {ex.Message}");
        }
        catch (System.InvalidOperationException ex)
        {
            sw.Stop();
            return DocResult<WordDocument>.Failure($"Invalid document format: {ex.Message}");
        }
        catch (System.OperationCanceledException)
        {
            sw.Stop();
            return DocResult<WordDocument>.Failure("Merge operation was cancelled.");
        }
    }
}
