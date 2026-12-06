using FluentDocx.Model;

namespace FluentDocx.Template;

/// <summary>
/// Renders one document per record from a single template plus data.
/// </summary>
/// <remarks>
/// <para>
/// The template is cloned once per record, filled by the caller's callback, and written to
/// <c>{index}.{extension}</c> in <paramref name="outputPath"/>. Each clone carries the
/// template's own <see cref="EngineOptions"/>, so a batch never silently falls back to the
/// default strategies halfway through.
/// </para>
/// <para>
/// Only the template's <em>content</em> is cloned — see <see cref="DocumentModel.CloneContent"/>.
/// Styles, properties and page content belong to the template and are not copied per record.
/// </para>
/// </remarks>
internal sealed class BatchRenderer
{
    private static readonly string[] SupportedExtensions = ["docx", "pdf"];

    private readonly WordDocument _template;
    private readonly string _extension;

    /// <summary>
    /// Binds a renderer to <paramref name="template"/> and the extension each output file
    /// will carry. The extension is validated here so the sync and async paths cannot drift.
    /// </summary>
    /// <exception cref="ArgumentNullException">
    /// <paramref name="template"/> or <paramref name="extension"/> is <see langword="null"/>.
    /// </exception>
    /// <exception cref="ArgumentException">
    /// <paramref name="extension"/> is neither <c>docx</c> nor <c>pdf</c>.
    /// </exception>
    public BatchRenderer(WordDocument template, string extension)
    {
        ArgumentNullException.ThrowIfNull(template);
        ArgumentNullException.ThrowIfNull(extension);

        if (!SupportedExtensions.Contains(extension, StringComparer.OrdinalIgnoreCase))
        {
            throw new ArgumentException(
                $"Unsupported extension '{extension}'. Expected docx or pdf.", nameof(extension));
        }

        _template = template;
        _extension = extension;
    }

    /// <summary>Renders one file per record. Returns the number written.</summary>
    /// <exception cref="ArgumentNullException">
    /// <paramref name="records"/>, <paramref name="fill"/> or <paramref name="outputPath"/>
    /// is <see langword="null"/>.
    /// </exception>
    public int Render<T>(IEnumerable<T> records, Action<T, WordDocument> fill, string outputPath)
    {
        ArgumentNullException.ThrowIfNull(records);
        ArgumentNullException.ThrowIfNull(fill);
        ArgumentNullException.ThrowIfNull(outputPath);

        Directory.CreateDirectory(outputPath);

        var index = 0;
        foreach (var record in records)
        {
            var clone = _template.CloneContent();
            fill(record, clone);
            clone.SaveAs(Path.Combine(outputPath, $"{index}.{_extension}"));
            index++;
        }

        return index;
    }

    /// <summary>Renders one file per record asynchronously. Returns the number written.</summary>
    /// <exception cref="ArgumentNullException">
    /// <paramref name="records"/>, <paramref name="fill"/> or <paramref name="outputPath"/>
    /// is <see langword="null"/>.
    /// </exception>
    public async Task<int> RenderAsync<T>(
        IEnumerable<T> records, Func<T, WordDocument, Task> fill, string outputPath)
    {
        ArgumentNullException.ThrowIfNull(records);
        ArgumentNullException.ThrowIfNull(fill);
        ArgumentNullException.ThrowIfNull(outputPath);

        Directory.CreateDirectory(outputPath);

        var index = 0;
        foreach (var record in records)
        {
            var clone = _template.CloneContent();
            await fill(record, clone);
            await clone.SaveAsAsync(Path.Combine(outputPath, $"{index}.{_extension}"));
            index++;
        }

        return index;
    }
}