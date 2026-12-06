using FluentDocx.Serialization;

namespace FluentDocx.Model;

/// <summary>
/// Fluent entry point for building a Word document. Every <c>Add*</c> method
/// returns <c>this</c> so calls can be chained. The document is the single
/// source of truth; it is serialized to <c>.docx</c> (Open XML SDK) and
/// <c>.pdf</c> (QuestPDF) on demand.
/// </summary>
/// <remarks>
/// I/O is synchronous in v1. <see cref="IDisposable"/> is implemented to keep the
/// public surface stable as later versions acquire resources; it is a no-op in v1.
/// </remarks>
public sealed class WordDocument : IDisposable
{
    private readonly List<WordElement> _elements = new();
    private readonly Dictionary<string, WordStyle> _styles = new();
    private readonly WordProperties _properties = new();

    /// <summary>The strategies this document uses. Fixed at construction; never changes.</summary>
    private readonly EngineOptions _options;

    /// <summary>The elements in document order. Exposed for tests and serializers.</summary>
    public IReadOnlyList<WordElement> Elements => _elements.AsReadOnly();

    /// <summary>Adds an element directly (used by polymorphic <c>ApplyTo</c> from CloneForMerge).</summary>
    internal void AddElement(WordElement element) => _elements.Add(element);

    /// <summary>
    /// Adds a collection of elements to the document. Used by high-level builders (e.g., CvStudio)
    /// to append their rendered output in bulk.
    /// </summary>
    public void AddElements(IEnumerable<WordElement> elements)
    {
        ArgumentNullException.ThrowIfNull(elements);
        foreach (var element in elements)
            _elements.Add(element);
    }

    /// <summary>
    /// The document-global header content, or <see langword="null"/> if none was set.
    /// Internal content model consumed by the serializers; configured through
    /// <see cref="Header(Action{WordPageContentBuilder})"/>.
    /// </summary>
    internal WordPageContent? HeaderContent { get; private set; }

    /// <summary>
    /// The document-global footer content, or <see langword="null"/> if none was set.
    /// Internal content model consumed by the serializers; configured through
    /// <see cref="Footer(Action{WordPageContentBuilder})"/>.
    /// </summary>
    internal WordPageContent? FooterContent { get; private set; }

    /// <summary>The page orientation for this document. Default: Portrait.</summary>
    internal WordPageOrientation PageOrientation { get; set; } = WordPageOrientation.Portrait;

    /// <summary>The watermark configuration for this document, or <see langword="null"/> if none.</summary>
    internal WordWatermark? WatermarkContent { get; set; }

    #region Page orientation

    /// <summary>Switches the page layout to landscape.</summary>
    public WordDocument Landscape()
    {
        PageOrientation = WordPageOrientation.Landscape;
        return this;
    }

    /// <summary>Switches the page layout to portrait (default).</summary>
    public WordDocument Portrait()
    {
        PageOrientation = WordPageOrientation.Portrait;
        return this;
    }

    #endregion

    #region Watermark

    /// <summary>Sets a document-wide watermark text.</summary>
    public WordDocument SetWatermark(string text, WordColor? color = null, double? fontSize = null)
    {
        ArgumentNullException.ThrowIfNull(text);
        WatermarkContent = new WordWatermark
        {
            Text = text,
            Color = color,
            FontSize = fontSize ?? 42,
        };
        return this;
    }

    /// <summary>Clears any previously set watermark.</summary>
    public WordDocument ClearWatermark()
    {
        WatermarkContent = null;
        return this;
    }

    #endregion

    #region Object creation

    /// <summary>Creates an empty, in-memory document with no stored output path.</summary>
    public static WordDocument Create() => new(EngineOptions.Default);

    /// <summary>
    /// Creates an empty, in-memory document using <paramref name="options"/>.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="options"/> is <see langword="null"/>.</exception>
    public static WordDocument Create(EngineOptions options)
    {
        ArgumentNullException.ThrowIfNull(options);
        return new(options);
    }

    /// <summary>
    /// Creates an empty, in-memory document and stores <paramref name="path"/> so that a
    /// later <c>Save()</c> (no argument) can write to it. This does not write a file.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="path"/> is <see langword="null"/>.</exception>
    public static WordDocument Create(string path) => Create(path, EngineOptions.Default);

    /// <summary>
    /// Creates an empty, in-memory document and stores <paramref name="path"/>, using
    /// <paramref name="options"/>. This does not write a file.
    /// </summary>
    /// <exception cref="ArgumentNullException">
    /// <paramref name="path"/> or <paramref name="options"/> is <see langword="null"/>.
    /// </exception>
    public static WordDocument Create(string path, EngineOptions options)
    {
        ArgumentNullException.ThrowIfNull(path);
        ArgumentNullException.ThrowIfNull(options);
        var doc = new WordDocument(options) { _path = path };
        return doc;
    }

    #region Load existing .docx

    public static WordDocument Load(string path) => Load(path, EngineOptions.Default);

    /// <summary>
    /// Loads an existing .docx file into a new WordDocument using <paramref name="options"/>.
    /// </summary>
    /// <exception cref="ArgumentNullException">
    /// <paramref name="path"/> or <paramref name="options"/> is <see langword="null"/>.
    /// </exception>
    public static WordDocument Load(string path, EngineOptions options)
    {
        ArgumentNullException.ThrowIfNull(path);
        ArgumentNullException.ThrowIfNull(options);
        using var stream = File.OpenRead(path);
        return LoadInternal(options.DocxLoader(), stream, options);
    }

    /// <summary>
    /// Loads an existing .docx from a stream. Uses the <see cref="EngineOptions.DocxLoader"/>
    /// strategy to parse the content.
    /// </summary>
    public static WordDocument Load(Stream source) => Load(source, EngineOptions.Default);

    /// <summary>
    /// Loads an existing .docx from a stream using <paramref name="options"/>.
    /// </summary>
    /// <exception cref="ArgumentNullException">
    /// <paramref name="source"/> or <paramref name="options"/> is <see langword="null"/>.
    /// </exception>
    public static WordDocument Load(Stream source, EngineOptions options)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(options);
        return LoadInternal(options.DocxLoader(), source, options);
    }

    /// <summary>Loads an existing .docx file from <paramref name="path"/> asynchronously.
    /// Reads the file bytes then delegates to <see cref="Load(Stream, EngineOptions)"/>.</summary>
    public static async Task<WordDocument> LoadAsync(
        string path, CancellationToken ct = default, EngineOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        var bytes = await File.ReadAllBytesAsync(path, ct);
        return Load(new MemoryStream(bytes), options ?? EngineOptions.Default);
    }

    private static WordDocument LoadInternal(IDocxLoader loader, Stream source, EngineOptions options)
    {
        var doc = new WordDocument(options);
        loader.Load(doc, source);
        return doc;
    }

    /// <summary>Appends all elements from another <see cref="WordDocument"/> into this one.</summary>
    public void Append(WordDocument other)
    {
        ArgumentNullException.ThrowIfNull(other);
        foreach (var element in other._elements)
            element.ApplyTo(this);
    }

    /// <summary>
    /// Loads multiple .docx files and merges them into a single document.
    /// The first file is loaded; subsequent files are appended.
    /// </summary>
    public static WordDocument Merge(params string[] paths) => Merge(EngineOptions.Default, paths);

    /// <summary>
    /// Loads multiple .docx files and merges them into a single document using
    /// <paramref name="options"/>. The first file is loaded; subsequent files are appended.
    /// </summary>
    public static WordDocument Merge(EngineOptions options, params string[] paths)
    {
        ArgumentNullException.ThrowIfNull(paths);
        if (paths.Length == 0)
            throw new ArgumentException("At least one path is required.", nameof(paths));

        var result = Load(paths[0], options);
        for (var i = 1; i < paths.Length; i++)
        {
            using var other = Load(paths[i], options);
            result.Append(other);
        }
        return result;
    }

    /// <summary>
    /// Loads multiple .docx files and merges them into a single document
    /// asynchronously. Reads each file's bytes concurrently, then builds
    /// the merged document and returns it.
    /// </summary>
    public static Task<WordDocument> MergeAsync(params string[] paths)
        => MergeAsync(EngineOptions.Default, paths);

    /// <summary>
    /// Loads multiple .docx files and merges them into a single document
    /// asynchronously using <paramref name="options"/>.
    /// </summary>
    public static async Task<WordDocument> MergeAsync(EngineOptions options, params string[] paths)
    {
        ArgumentNullException.ThrowIfNull(paths);
        if (paths.Length == 0)
            throw new ArgumentException("At least one path is required.", nameof(paths));

        var tasks = Array.ConvertAll(paths, p => File.ReadAllBytesAsync(p));
        var bytes = await Task.WhenAll(tasks);

        WordDocument result;
        using (var ms = new MemoryStream(bytes[0]))
            result = Load(ms, options);

        for (var i = 1; i < paths.Length; i++)
        {
            using var otherMs = new MemoryStream(bytes[i]);
            using var other = Load(otherMs, options);
            result.Append(other);
        }
        return result;
    }

    #endregion

    /// <summary>
    /// Constructor carrying the document's strategies. Defaults to
    /// <see cref="EngineOptions.Default"/>; tests and callers may inject their own.
    /// </summary>
    internal WordDocument(EngineOptions? options = null)
    {
        _options = options ?? EngineOptions.Default;
    }

    #endregion

    #region Core elements

    /// <summary>Adds a heading paragraph.</summary>
    public WordDocument AddHeading(string text, int level = 1)
    {
        if (level is < 1 or > 9)
        {
            throw new ArgumentOutOfRangeException(
                nameof(level),
                level,
                "Heading level must be between 1 and 9.");
        }

        _elements.Add(new WordParagraph(text ?? string.Empty) { HeadingLevel = level });
        return this;
    }

    /// <summary>Adds a body paragraph with the given text.</summary>
    public WordDocument AddParagraph(string text)
    {
        _elements.Add(new WordParagraph(text ?? string.Empty));
        return this;
    }

    /// <summary>
    /// Adds a body paragraph, configured through the lambda. The paragraph is appended after the lambda runs.
    /// </summary>
    public WordDocument AddParagraph(Action<WordParagraph> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var paragraph = new WordParagraph(string.Empty);
        configure(paragraph);

        // If user set Text/Bold/Italic/FontSize/FontName via flat properties,
        // replace the default empty run with a single formatted run.
        if (paragraph.Bold || paragraph.Italic || paragraph.FontSize.HasValue || !string.IsNullOrEmpty(paragraph.FontName) || !string.IsNullOrEmpty(paragraph.Text))
        {
            paragraph._runs.Clear();
            var run = new WordRun(paragraph.Text)
            {
                Bold = paragraph.Bold, Italic = paragraph.Italic,
                FontSize = paragraph.FontSize, FontName = paragraph.FontName
            };
            paragraph._runs.Add(run);
        }

        _elements.Add(paragraph);
        return this;
    }

    /// <summary>
    /// Adds a table, configured through the lambda:
    /// <c>AddTable(t => t.AddRow("a", "b").AddRow("c", "d"))</c>.
    /// </summary>
    public WordDocument AddTable(Action<WordTable> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var table = new WordTable();
        configure(table);
        _elements.Add(table);
        return this;
    }

    #endregion

    #region Header / Footer

    /// <summary>
    /// Sets the document-global header, configured through the lambda.
    /// </summary>
    public WordDocument Header(Action<WordPageContentBuilder> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var builder = new WordPageContentBuilder();
        configure(builder);
        HeaderContent = builder.Build();
        return this;
    }

    /// <summary>
    /// Sets the document-global footer, configured through the lambda.
    /// </summary>
    public WordDocument Footer(Action<WordPageContentBuilder> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var builder = new WordPageContentBuilder();
        configure(builder);
        FooterContent = builder.Build();
        return this;
    }

    #endregion

    #region Section break

    /// <summary>Starts a new section on a new page (a <see cref="WordSection"/> element).</summary>
    public WordDocument AddSection()
    {
        _elements.Add(new WordSection());
        return this;
    }

    #endregion

    #region Multi-run paragraph

    /// <summary>Adds a multi-run body paragraph, configured through the lambda.</summary>
    public WordDocument AddParagraph(Action<WordRunBuilder> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var builder = new WordRunBuilder();
        configure(builder);
        var paragraph = new WordParagraph();
        builder.BuildInto(paragraph);
        _elements.Add(paragraph);
        return this;
    }

    #endregion

    #region Styles and properties

    /// <summary>Registers a named style. Last call per name wins.</summary>
    public WordDocument Style(string name, Action<WordStyle> configure)
    {
        ArgumentNullException.ThrowIfNull(name);
        ArgumentNullException.ThrowIfNull(configure);
        var style = new WordStyle(name);
        configure(style);
        _styles[name] = style;
        return this;
    }

    /// <summary>Configures document metadata (author, title, etc.).</summary>
    public WordDocument Properties(Action<WordProperties> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        configure(_properties);
        return this;
    }

    #endregion

    #region Images

    /// <summary>Adds an inline image from raw bytes.</summary>
    public WordDocument AddImage(byte[] data, string format)
    {
        _elements.Add(new WordImage(data, format));
        return this;
    }

    /// <summary>Adds an inline image from raw bytes with optional dimensions.</summary>
    public WordDocument AddImage(byte[] data, string format, double? widthPt = null, double? heightPt = null)
    {
        _elements.Add(new WordImage(data, format, widthPt, heightPt));
        return this;
    }

    /// <summary>Adds an inline image from a file path.</summary>
    public WordDocument AddImage(string path, double? widthPt = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        var data = File.ReadAllBytes(path);
        var format = Path.GetExtension(path).TrimStart('.').ToLowerInvariant() switch
        {
            "png"  => "png",
            "jpg" or "jpeg" => "jpeg",
            "gif"  => "gif",
            "bmp"  => "bmp",
            "webp" => "webp",
            _      => "png", // default to PNG for unknown formats
        };
        return AddImage(data, format, widthPt);
    }

    #endregion

    #region Hyperlinks

    /// <summary>Adds a hyperlink element.</summary>
    public WordDocument AddHyperlink(string text, string url)
    {
        _elements.Add(new WordHyperlink(text, url));
        return this;
    }

    #endregion

    #region Lists

    /// <summary>Adds a bulleted list item.</summary>
    public WordDocument AddBullet(string text)
    {
        _elements.Add(new WordListItem(text ?? string.Empty, isNumbered: false));
        return this;
    }

    /// <summary>Adds a numbered list item.</summary>
    public WordDocument AddNumber(string text)
    {
        _elements.Add(new WordListItem(text ?? string.Empty, isNumbered: true));
        return this;
    }

    #endregion

    #region Footnotes and endnotes

    /// <summary>
    /// Adds a footnote: a superscript reference mark inline in the body whose text is
    /// rendered at the bottom of the page. Numbers are assigned sequentially.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="text"/> is <see langword="null"/>.</exception>
    public WordDocument AddFootnote(string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        _elements.Add(new WordFootnote(text));
        return this;
    }

    /// <summary>
    /// Adds an endnote: like a footnote, but its text is rendered at the end of the
    /// document. Numbers are assigned sequentially.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="text"/> is <see langword="null"/>.</exception>
    public WordDocument AddEndnote(string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        _elements.Add(new WordEndnote(text));
        return this;
    }

    /// <summary>
    /// Adds a comment anchored at this position in the document. Ids are assigned
    /// sequentially unless one is set explicitly.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="text"/> is <see langword="null"/>.</exception>
    public WordDocument AddComment(string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        _elements.Add(new WordComment(text));
        return this;
    }

    /// <summary>
    /// Adds a comment configured by <paramref name="configure"/> — author, initials
    /// and date among the settable properties.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="configure"/> is <see langword="null"/>.</exception>
    public WordDocument AddComment(Action<WordComment> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var comment = new WordComment();
        configure(comment);
        _elements.Add(comment);
        return this;
    }

    #endregion

    #region Styles and properties (accessors)

    /// <summary>The registered styles, exposed for serializers.</summary>
    internal IReadOnlyDictionary<string, WordStyle> Styles => _styles.AsReadOnly();

    /// <summary>The document metadata (author, title, etc.).</summary>
    public WordProperties PropertiesModel => _properties;

    #endregion

    #region Synchronous I/O routing

    /// <summary>
    /// Writes the document to the path stored by <see cref="Create(string)"/>, routing by extension.
    /// </summary>
    public void Save()
    {
        if (_path is null)
            throw new InvalidOperationException(
                "No output path. Provide one via Create(path), or call SaveAs(path)/SavePdf(path).");
        SaveAs(_path);
    }

    /// <summary>Writes to <paramref name="path"/>, routing by (case-insensitive) extension.</summary>
    public void SaveAs(string path)
    {
        ArgumentNullException.ThrowIfNull(path);
        switch (Path.GetExtension(path).ToLowerInvariant())
        {
            case ".docx":
                WriteFile(path, stream => _options.Docx().Serialize(this, stream));
                break;
            case ".pdf":
                WriteFile(path, stream => _options.Pdf().Export(this, stream));
                break;
            default:
                throw new ArgumentException(
                    $"Unrecognized file extension '{Path.GetExtension(path)}'. Expected .docx or .pdf.",
                    nameof(path));
        }
    }

    /// <summary>Forces a PDF export to <paramref name="path"/>, regardless of extension.</summary>
    public void SavePdf(string path)
    {
        ArgumentNullException.ThrowIfNull(path);
        WriteFile(path, stream => _options.Pdf().Export(this, stream));
    }

    #endregion

    #region Asynchronous I/O routing

    /// <summary>
    /// Writes the document to the path stored by <see cref="Create(string)"/> asynchronously, 
    /// routing by extension.
    /// </summary>
    public async Task SaveAsync()
    {
        if (_path is null)
            throw new InvalidOperationException(
                "No output path. Provide one via Create(path), or call SaveAsAsync(path)/SavePdfAsync(path).");
        await SaveAsAsync(_path);
    }

    /// <summary>Writes to <paramref name="path"/> asynchronously, routing by (case-insensitive) extension.</summary>
    public async Task SaveAsAsync(string path)
    {
        ArgumentNullException.ThrowIfNull(path);
        switch (Path.GetExtension(path).ToLowerInvariant())
        {
            case ".docx":
                await WriteFileAsync(path, s => _options.Docx().Serialize(this, s));
                break;
            case ".pdf":
                await WriteFileAsync(path, s => _options.Pdf().Export(this, s));
                break;
            default:
                throw new ArgumentException(
                    $"Unrecognized file extension '{Path.GetExtension(path)}'. Expected .docx or .pdf.",
                    nameof(path));
        }
    }

    /// <summary>Forces an asynchronous PDF export to <paramref name="path"/>, regardless of extension.</summary>
    public async Task SavePdfAsync(string path)
    {
        ArgumentNullException.ThrowIfNull(path);
        await WriteFileAsync(path, s => _options.Pdf().Export(this, s));
    }

    #endregion

    #region File helpers

    private void WriteFile(string path, Action<Stream> write)
    {
        using var stream = File.Create(path);
        write(stream);
    }

    /// <summary>Writes bytes to a file asynchronously.</summary>
    private static async Task WriteFileAsync(string path, Action<Stream> write)
    {
        var ms = new MemoryStream();
        write(ms);
        ms.Seek(0, SeekOrigin.Begin);
        await using var fs = new FileStream(path, FileMode.Create, FileAccess.Write, 
            FileShare.None, bufferSize: 4096, useAsync: true);
        await ms.CopyToAsync(fs);
    }

    /// <summary>The stored path from <see cref="Create(string)"/>; null if not set.</summary>
    private string? _path;

    #endregion

    #region Template engine

    /// <summary>
    /// Replaces all occurrences of the template token <c>"{{<paramref name="key"/>}}" </c> in
    /// paragraph text with <paramref name="value"/>. Returns <c>this</c> for chaining.
    /// </summary>
    public WordDocument Replace(string key, string? value)
    {
        ArgumentNullException.ThrowIfNull(key);
        var token = "{{" + key + "}}";
        foreach (var element in _elements)
        {
            if (element is WordParagraph para)
            {
                // Update Text property for backward compat.
                if (!string.IsNullOrEmpty(para.Text) && para.Text.Contains(token))
                    para.Text = para.Text.Replace(token, value ?? string.Empty);
                // Join all runs, replace token, then split back to runs proportionally.
                var runs = para._runs.ToList();
                var combined = string.Concat(runs.Select(r => r.Text));
                if (!combined.Contains(token)) continue;
                var replaced = combined.Replace(token, value ?? string.Empty);
                // Distribute character spans across runs proportionally.
                var idx = 0;
                foreach (var run in runs)
                {
                    var span = Math.Min(replaced.Length - idx, run.Text.Length);
                    if (span > 0)
                    {
                        run.Text = replaced.Substring(idx, span);
                        idx += span;
                    }
                    else
                    {
                        run.Text = string.Empty;
                    }
                }
                // If runs consumed less text than replaced, pad last run.
                if (idx < replaced.Length && runs.Count > 0)
                    runs[runs.Count - 1].Text += replaced.Substring(idx);
            }
        }
        return this;
    }

    /// <summary>
    /// Renders a batch of documents from template data. Each record produces one file in
    /// <paramref name="outputPath"/> with the given <paramref name="extension"/> (.docx or .pdf).
    /// </summary>
    public WordDocument Merge<T>(IEnumerable<T> records, Action<T, WordDocument> fill, string outputPath, string extension)
    {
        ArgumentNullException.ThrowIfNull(records);
        ArgumentNullException.ThrowIfNull(fill);
        ArgumentNullException.ThrowIfNull(outputPath);
        ArgumentNullException.ThrowIfNull(extension);

        var validExtensions = new[] { "docx", "pdf" };
        if (!validExtensions.Contains(extension, StringComparer.OrdinalIgnoreCase))
            throw new ArgumentException($"Unsupported extension '{extension}'. Expected docx or pdf.", nameof(extension));

        Directory.CreateDirectory(outputPath);

        int index = 0;
        foreach (var record in records)
        {
            var clone = CloneForMerge();
            fill(record, clone);
            var fileName = Path.Combine(outputPath, $"{index}.{extension}");
            clone.SaveAs(fileName);
            index++;
        }

        return this;
    }

    /// <summary>
    /// Renders a batch of documents from template data asynchronously.
    /// Each record produces one file in <paramref name="outputPath"/> with
    /// the given <paramref name="extension"/> (.docx or .pdf).
    /// </summary>
    public async Task MergeAsync<T>(
        IEnumerable<T> records,
        Func<T, WordDocument, Task> fill,
        string outputPath,
        string extension)
    {
        ArgumentNullException.ThrowIfNull(records);
        ArgumentNullException.ThrowIfNull(fill);
        ArgumentNullException.ThrowIfNull(outputPath);
        ArgumentNullException.ThrowIfNull(extension);

        var validExtensions = new[] { "docx", "pdf" };
        if (!validExtensions.Contains(extension, StringComparer.OrdinalIgnoreCase))
            throw new ArgumentException($"Unsupported extension '{extension}'. Expected docx or pdf.", nameof(extension));

        Directory.CreateDirectory(outputPath);

        int index = 0;
        foreach (var record in records)
        {
            var clone = CloneForMerge();
            await fill(record, clone);
            var fileName = Path.Combine(outputPath, $"{index}.{extension}");
            await clone.SaveAsAsync(fileName);
            index++;
        }
    }

    /// <summary>Redacts paragraph/bullet text matching the selector.</summary>
    public WordDocument Redact(Func<string, bool> selector)
    {
        ArgumentNullException.ThrowIfNull(selector);
        var redactor = _options.Redactor();
        redactor.Redact(this, selector);
        return this;
    }

    private WordDocument CloneForMerge()
    {
        var clone = new WordDocument(_options);
        // Deep-copy elements via polymorphism: each element knows how to apply itself.
        foreach (var element in _elements)
            element.ApplyTo(clone);
        return clone;
    }

    #endregion

    /// <summary>Reserved for future resource cleanup; a no-op in v1.</summary>
    public void Dispose() { }
}
