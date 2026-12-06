using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Writes a document to disk, choosing the writer from the file's extension.
/// </summary>
/// <remarks>
/// <para>
/// One place decides ".docx means the DOCX serializer, .pdf means the PDF exporter, anything
/// else is an error". That rule used to live inside <see cref="WordDocument"/>, which made the
/// document's fluent surface double as its I/O — a class that accumulated content could not
/// also be the thing that knew how a path maps to a strategy.
/// </para>
/// <para>
/// The writers come from the document's <see cref="EngineOptions"/>, so two documents
/// configured differently write with different strategies and cannot interfere.
/// </para>
/// </remarks>
internal sealed class DocumentOutput
{
    private readonly EngineOptions _options;

    /// <summary>Constructs an output writer bound to <paramref name="options"/>.</summary>
    /// <exception cref="ArgumentNullException"><paramref name="options"/> is <see langword="null"/>.</exception>
    public DocumentOutput(EngineOptions options)
    {
        ArgumentNullException.ThrowIfNull(options);
        _options = options;
    }

    /// <summary>
    /// Writes to the path the document was created with, routing by that path's extension.
    /// </summary>
    /// <exception cref="InvalidOperationException">The document was created without a path.</exception>
    public void Save(WordDocument document)
    {
        ArgumentNullException.ThrowIfNull(document);
        var path = document.Model.OutputPath;
        if (path is null)
        {
            throw new InvalidOperationException(
                "No output path. Provide one via Create(path), or call SaveAs(path)/SavePdf(path).");
        }

        SaveAs(document, path);
    }

    /// <summary>Writes to <paramref name="path"/>, routing by its (case-insensitive) extension.</summary>
    /// <exception cref="ArgumentException">The extension is neither <c>.docx</c> nor <c>.pdf</c>.</exception>
    public void SaveAs(WordDocument document, string path)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(path);

        switch (Path.GetExtension(path).ToLowerInvariant())
        {
            case ".docx":
                WriteFile(path, stream => _options.Docx().Serialize(document, stream));
                break;
            case ".pdf":
                WriteFile(path, stream => _options.Pdf().Export(document, stream));
                break;
            default:
                throw new ArgumentException(
                    $"Unrecognized file extension '{Path.GetExtension(path)}'. Expected .docx or .pdf.",
                    nameof(path));
        }
    }

    /// <summary>Forces a PDF export to <paramref name="path"/>, regardless of extension.</summary>
    public void SavePdf(WordDocument document, string path)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(path);
        WriteFile(path, stream => _options.Pdf().Export(document, stream));
    }

    /// <summary>
    /// Writes to the path the document was created with, asynchronously, routing by that
    /// path's extension.
    /// </summary>
    /// <exception cref="InvalidOperationException">The document was created without a path.</exception>
    public async Task SaveAsync(WordDocument document)
    {
        ArgumentNullException.ThrowIfNull(document);
        var path = document.Model.OutputPath;
        if (path is null)
        {
            throw new InvalidOperationException(
                "No output path. Provide one via Create(path), or call SaveAsAsync(path)/SavePdfAsync(path).");
        }

        await SaveAsAsync(document, path);
    }

    /// <summary>Writes to <paramref name="path"/> asynchronously, routing by its extension.</summary>
    /// <exception cref="ArgumentException">The extension is neither <c>.docx</c> nor <c>.pdf</c>.</exception>
    public async Task SaveAsAsync(WordDocument document, string path)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(path);

        switch (Path.GetExtension(path).ToLowerInvariant())
        {
            case ".docx":
                await WriteFileAsync(path, stream => _options.Docx().Serialize(document, stream));
                break;
            case ".pdf":
                await WriteFileAsync(path, stream => _options.Pdf().Export(document, stream));
                break;
            default:
                throw new ArgumentException(
                    $"Unrecognized file extension '{Path.GetExtension(path)}'. Expected .docx or .pdf.",
                    nameof(path));
        }
    }

    /// <summary>Forces an asynchronous PDF export to <paramref name="path"/>, regardless of extension.</summary>
    public async Task SavePdfAsync(WordDocument document, string path)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(path);
        await WriteFileAsync(path, stream => _options.Pdf().Export(document, stream));
    }

    private static void WriteFile(string path, Action<Stream> write)
    {
        using var stream = File.Create(path);
        write(stream);
    }

    /// <summary>
    /// Renders into memory first, then writes the finished package to the file.
    /// </summary>
    /// <remarks>
    /// <para>
    /// Rendering before the file is opened matters: a writer that throws must not leave the
    /// caller's existing file truncated.
    /// </para>
    /// <para>
    /// <see cref="MemoryStream.ToArray"/> is used rather than <c>Seek</c> plus
    /// <c>CopyToAsync</c> because a writer is free to wrap the stream it is handed and dispose
    /// it — a <see cref="StreamWriter"/> does exactly that — and a copy would then be seeking on
    /// a closed stream. <c>ToArray</c> reads the bytes out regardless.
    /// </para>
    /// </remarks>
    private static async Task WriteFileAsync(string path, Action<Stream> write)
    {
        using var ms = new MemoryStream();
        write(ms);
        var bytes = ms.ToArray();

        await using var stream = new FileStream(
            path, FileMode.Create, FileAccess.Write, FileShare.None, bufferSize: 4096, useAsync: true);
        await stream.WriteAsync(bytes);
    }
}