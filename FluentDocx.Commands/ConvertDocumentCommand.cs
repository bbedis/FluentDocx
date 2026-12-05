using FluentDocx.Abstractions;
using FluentDocx.Model;

namespace FluentDocx.Commands;

/// <summary>
/// Command that converts a DOCX document to another format (PDF, etc.).
/// </summary>
public sealed class ConvertDocumentCommand : ICommand<byte[]>
{
    /// <summary>Path to the source DOCX file.</summary>
    public string SourcePath { get; }

    /// <summary>The target format (e.g., "pdf", "docx").</summary>
    public string TargetFormat { get; }

    /// <summary>
    /// Creates a new convert command.
    /// </summary>
    public ConvertDocumentCommand(string sourcePath, string targetFormat)
    {
        SourcePath = sourcePath ?? throw new ArgumentNullException(nameof(sourcePath));
        TargetFormat = targetFormat ?? throw new ArgumentNullException(nameof(targetFormat));
    }

    /// <inheritdoc />
    public DocResult<byte[]> Execute(ICommandContext context)
    {
        var sw = System.Diagnostics.Stopwatch.StartNew();

        try
        {
            var doc = WordDocument.Load(SourcePath);
            var targetFormat = TargetFormat.ToLowerInvariant();

            using var ms = targetFormat switch
            {
                "pdf" => new System.IO.MemoryStream(),
                _ => throw new Abstractions.DocUnsupportedException(TargetFormat)
            };

            var exporter = FluentDocx.Serialization.Serializers.Pdf();
            exporter.Export(doc, ms);

            ms.Position = 0;
            var bytes = ms.ToArray();

            sw.Stop();
            return DocResult<byte[]>.Success(bytes);
        }
        catch (Abstractions.DocUnsupportedException)
        {
            sw.Stop();
            return DocResult<byte[]>.Failure($"Unsupported target format: {TargetFormat}");
        }
        catch (System.IO.FileNotFoundException ex)
        {
            sw.Stop();
            return DocResult<byte[]>.Failure($"Source file not found: {ex.Message}");
        }
        catch (Exception ex)
        {
            sw.Stop();
            return DocResult<byte[]>.Failure($"Error converting document: {ex.Message}");
        }
    }
}
