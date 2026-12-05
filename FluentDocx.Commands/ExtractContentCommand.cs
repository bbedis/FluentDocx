using FluentDocx.Abstractions;
using FluentDocx.Model;

namespace FluentDocx.Commands;

/// <summary>
/// Command that extracts text content from a DOCX document.
/// </summary>
public sealed class ExtractContentCommand : ICommand<string>
{
    /// <summary>Path to the DOCX file to extract text from.</summary>
    public string Path { get; }

    /// <summary>
    /// Creates a new extract command.
    /// </summary>
    public ExtractContentCommand(string path)
    {
        Path = path ?? throw new ArgumentNullException(nameof(path));
    }

    /// <inheritdoc />
    public DocResult<string> Execute(ICommandContext context)
    {
        var sw = System.Diagnostics.Stopwatch.StartNew();

        try
        {
            var doc = WordDocument.Load(Path);
            var textBuilder = new System.Text.StringBuilder();

            foreach (var element in doc.Elements)
            {
                if (element is WordParagraph para)
                    textBuilder.AppendLine(para.Text);
                else if (element is WordListItem item)
                    textBuilder.AppendLine(item.Text);
                else if (element is WordHyperlink link)
                    textBuilder.AppendLine(link.Text);
            }

            sw.Stop();
            return DocResult<string>.Success(textBuilder.ToString());
        }
        catch (System.IO.FileNotFoundException ex)
        {
            sw.Stop();
            return DocResult<string>.Failure($"File not found: {ex.Message}");
        }
        catch (Exception ex)
        {
            sw.Stop();
            return DocResult<string>.Failure($"Error extracting content: {ex.Message}");
        }
    }
}
