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
    private readonly List<WordElement> _elements;
    private readonly Dictionary<string, WordStyle> _styles = new();
    private readonly WordProperties _properties = new();

    /// <summary>The elements in document order. Exposed for tests and serializers.</summary>
    public IReadOnlyList<WordElement> Elements => _elements.AsReadOnly();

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

    private WordDocument()
    {
        _elements = new List<WordElement>();
    }

    /// <summary>Creates an empty, in-memory document with no stored output path.</summary>
    public static WordDocument Create() => new();

    /// <summary>
    /// Creates an empty, in-memory document and stores <paramref name="path"/> so that a
    /// later <c>Save()</c> (no argument) can write to it. This does not write a file.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="path"/> is <see langword="null"/>.</exception>
    public static WordDocument Create(string path)
    {
        ArgumentNullException.ThrowIfNull(path);
        var doc = new WordDocument { _path = path };
        return doc;
    }

    /// <summary>
    /// Adds a heading paragraph.
    /// </summary>
    /// <param name="text">The heading text.</param>
    /// <param name="level">The heading level, from 1 (most significant) to 9.</param>
    /// <exception cref="ArgumentOutOfRangeException">
    /// <paramref name="level"/> is outside the range 1..9.
    /// </exception>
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
    /// Adds a body paragraph, configured through the lambda (formatting is set on the
    /// paragraph properties). The paragraph is appended after the lambda runs.
    /// </summary>
    public WordDocument AddParagraph(Action<WordParagraph> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var paragraph = new WordParagraph(string.Empty);
        configure(paragraph);
        // Sync paragraph.Text into the first run so the serializer (which walks Runs) picks it up.
        // Runs is an immutable array-backed list — must rebuild to update.
        if (paragraph.Runs.Count > 0 && string.IsNullOrEmpty(paragraph.Runs[0].Text) && !string.IsNullOrEmpty(paragraph.Text))
        {
            var runsList = ((List<WordRun>)((IList<WordRun>)paragraph.Runs).ToList()).ToList();
            runsList[0] = new WordRun(paragraph.Text)
            {
                Bold = paragraph.Bold, Italic = paragraph.Italic,
                FontSize = paragraph.FontSize, FontName = paragraph.FontName
            };
            paragraph.Runs = runsList.AsReadOnly();
        }
        _elements.Add(paragraph);
        return this;
    }

    /// <summary>
    /// Adds a table, configured through the lambda:
    /// <c>AddTable(t =&gt; t.AddRow("a", "b").AddRow("c", "d"))</c>.
    /// </summary>
    public WordDocument AddTable(Action<WordTable> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var table = new WordTable();
        configure(table);
        _elements.Add(table);
        return this;
    }

    /// <summary>
    /// Sets the document-global header, configured through the lambda:
    /// <c>Header(h =&gt; h.AlignLeft().Text("Confidentiel"))</c>. A header is a single
    /// document-global value, so a second call replaces the first (last call wins).
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="configure"/> is <see langword="null"/>.</exception>
    public WordDocument Header(Action<WordPageContentBuilder> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var builder = new WordPageContentBuilder();
        configure(builder);
        HeaderContent = builder.Build();
        return this;
    }

    /// <summary>
    /// Sets the document-global footer, configured through the lambda:
    /// <c>Footer(f =&gt; f.AlignRight().Text("Page ").PageNumber().Text(" / ").TotalPages())</c>.
    /// A footer is a single document-global value, so a second call replaces the first
    /// (last call wins).
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="configure"/> is <see langword="null"/>.</exception>
    public WordDocument Footer(Action<WordPageContentBuilder> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var builder = new WordPageContentBuilder();
        configure(builder);
        FooterContent = builder.Build();
        return this;
    }

    /// <summary>
    /// Starts a new section on a new page (a <see cref="WordSection"/> element appended to
    /// the document body).
    /// </summary>
    public WordDocument AddSection()
    {
        _elements.Add(new WordSection());
        return this;
    }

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

    /// <summary>The registered styles, exposed for serializers.</summary>
    internal IReadOnlyDictionary<string, WordStyle> Styles => _styles.AsReadOnly();

    /// <summary>The document metadata, exposed for serializers.</summary>
    internal WordProperties PropertiesModel => _properties;

    /// <summary>
    /// Writes the document to the path stored by <see cref="Create(string)"/>, routing by
    /// extension (.docx or .pdf). Throws if no path was stored.
    /// </summary>
    /// <exception cref="InvalidOperationException">
    /// No path was stored via <see cref="Create(string)"/>.
    /// </exception>
    public void Save()
    {
        if (_path is null)
        {
            throw new InvalidOperationException(
                "No output path. Provide one via Create(path), or call SaveAs(path)/SavePdf(path).");
        }

        SaveAs(_path);
    }

    /// <summary>
    /// Writes the document to <paramref name="path"/>, routing by (case-insensitive) extension:
    /// <c>.docx</c> → DOCX serializer, <c>.pdf</c> → PDF exporter. Any other extension throws.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="path"/> is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentException">
    /// <paramref name="path"/> has an extension that is neither .docx nor .pdf.
    /// </exception>
    public void SaveAs(string path)
    {
        ArgumentNullException.ThrowIfNull(path);

        switch (Path.GetExtension(path).ToLowerInvariant())
        {
            case ".docx":
                WriteFile(path, stream => Serializers.Docx.Serialize(this, stream));
                break;

            case ".pdf":
                WriteFile(path, stream => Serializers.Pdf.Export(this, stream));
                break;

            default:
                throw new ArgumentException(
                    $"Unrecognized file extension '{Path.GetExtension(path)}'. Expected .docx or .pdf.",
                    nameof(path));
        }
    }

    /// <summary>
    /// Forces a PDF export to <paramref name="path"/>, regardless of extension.
    /// </summary>
    /// <exception cref="ArgumentNullException"><paramref name="path"/> is <see langword="null"/>.</exception>
    public void SavePdf(string path)
    {
        ArgumentNullException.ThrowIfNull(path);
        WriteFile(path, stream => Serializers.Pdf.Export(this, stream));
    }

    private void WriteFile(string path, Action<Stream> write)
    {
        // File.Create truncates/creates and is buffered; the serializer flushes on the using close.
        using var stream = File.Create(path);
        write(stream);
    }

    // Saved by Create(path); consumed by Save().
    private string? _path;

    /// <summary>Reserved for future resource cleanup; a no-op in v1.</summary>
    public void Dispose()
    {
    }
}
