using FluentDocx.Operations;
using FluentDocx.Serialization;
using FluentDocx.Template;

namespace FluentDocx.Model;

/// <summary>
/// Fluent entry point for building a Word document. Every <c>Add*</c> method returns
/// <c>this</c> so calls can be chained: <c>doc.AddParagraph("hi").Save()</c>.
/// </summary>
/// <remarks>
/// <para>
/// This class is the <em>builder</em>. What it builds lives in a <see cref="DocumentModel"/>,
/// the read/write strategies come from <see cref="EngineOptions"/>, the writing itself is
/// <see cref="DocumentOutput"/>, and token substitution is <see cref="TokenReplacer"/>. What
/// is left here is the surface a caller chains — accumulation, nothing else.
/// </para>
/// <para>
/// <see cref="IDisposable"/> is implemented to keep the public surface stable as later
/// versions acquire resources; it holds nothing today.
/// </para>
/// </remarks>
public sealed class WordDocument : IDisposable
{
    private readonly DocumentModel _model;
    private readonly EngineOptions _options;
    private readonly DocumentOutput _output;

    /// <summary>The content this document accumulates. Internal — see <see cref="DocumentModel"/>.</summary>
    internal DocumentModel Model => _model;

    /// <summary>The strategies this document was created with. Internal.</summary>
    internal EngineOptions Options => _options;

    /// <summary>The elements in document order.</summary>
    public IReadOnlyList<WordElement> Elements => _model.Elements;

    /// <summary>
    /// What <see cref="Load(string)"/> had to skip: one line per element or layer the
    /// loader could not read (a corrupt properties block, an unreadable style chain, a
    /// failing element). A best-effort load stays best-effort, but it no longer hides
    /// what it dropped. Empty on a document created here.
    /// </summary>
    public IReadOnlyList<string> LoadIssues => _model.LoadIssues;

    #region Page orientation

    /// <summary>
    /// Switches the page layout to landscape. A size the document already states turns to
    /// match — a loaded page states its size, and an orientation the written size
    /// contradicts is a page Word may redraw.
    /// </summary>
    /// <returns>This document, for chaining.</returns>
    public WordDocument Landscape() => PageSetup(p => p.Landscape());

    /// <summary>
    /// Switches the page layout to portrait (default). A size the document already states
    /// turns to match, as <see cref="Landscape"/> turns one.
    /// </summary>
    /// <returns>This document, for chaining.</returns>
    public WordDocument Portrait() => PageSetup(p => p.Portrait());

    /// <summary>
    /// States the document-global page setup — the size, the margins, the orientation and
    /// the chrome distances every section answers to when it states none of its own, and
    /// the setup of the last section, which carries no break of its own.
    /// </summary>
    /// <remarks>
    /// <para>
    /// A side the setup does not state is left as it was, so this refines a document
    /// rather than replacing it: <c>PageSetup(p =&gt; p.Margins(72, 72, 72, 72))</c> moves
    /// the margins and nothing else.
    /// </para>
    /// <para>
    /// One section differing from the rest is authored through
    /// <see cref="AddSection(Action{PageSetup})"/> — the section states only what differs.
    /// </para>
    /// </remarks>
    /// <param name="configure">Configures the setup.</param>
    /// <returns>This document, for chaining.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="configure"/> is <see langword="null"/>.</exception>
    public WordDocument PageSetup(Action<PageSetup> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var setup = new PageSetup();
        configure(setup);
        setup.ApplyTo(_model);
        return this;
    }

    /// <summary>
    /// States the page setup of one section of a document that already exists — including
    /// a section a document was <em>loaded</em> with, which the other overload cannot
    /// reach: it states the document as a whole, while a loaded section's own statement is
    /// what its pages answer to.
    /// </summary>
    /// <remarks>
    /// <para>
    /// Sections are numbered in document order from zero. Section 0 is the content before
    /// the first break, and a document with <c>n</c> breaks has <c>n + 1</c> sections: the
    /// last of them, index <c>n</c>, carries no break and is stated through the
    /// document-global statement, so <c>PageSetup(n, …)</c> and <c>PageSetup(…)</c> say
    /// the same thing.
    /// </para>
    /// <para>
    /// The section states only the sides the setup states — the pages around it keep the
    /// setup they had. "The third section landscape, the rest portrait" is therefore
    /// <c>PageSetup(2, p =&gt; p.Landscape())</c>, on a document whose first two sections
    /// already state portrait.
    /// </para>
    /// </remarks>
    /// <param name="sectionIndex">The zero-based index of the section to state.</param>
    /// <param name="configure">Configures the setup.</param>
    /// <returns>This document, for chaining.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="configure"/> is <see langword="null"/>.</exception>
    /// <exception cref="ArgumentOutOfRangeException">
    /// <paramref name="sectionIndex"/> is negative, or past the last section.
    /// </exception>
    public WordDocument PageSetup(int sectionIndex, Action<PageSetup> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        if (sectionIndex < 0)
        {
            throw new ArgumentOutOfRangeException(
                nameof(sectionIndex), sectionIndex, "Sections are numbered from zero.");
        }

        var breaks = _model.Elements.OfType<WordSection>().ToList();
        if (sectionIndex > breaks.Count)
        {
            throw new ArgumentOutOfRangeException(
                nameof(sectionIndex), sectionIndex,
                $"The document has {breaks.Count + 1} sections, numbered 0 through {breaks.Count}.");
        }

        var setup = new PageSetup();
        configure(setup);

        if (sectionIndex < breaks.Count)
            setup.ApplyTo(breaks[sectionIndex]);
        else
            setup.ApplyTo(_model);

        return this;
    }

    #endregion

    #region Watermark

    /// <summary>Sets a document-wide watermark text.</summary>
    public WordDocument SetWatermark(string text, WordColor? color = null, double? fontSize = null)
    {
        ArgumentNullException.ThrowIfNull(text);
        _model.Watermark = new WordWatermark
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
        _model.Watermark = null;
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
        var doc = new WordDocument(options);
        doc.Model.OutputPath = path;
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

        // Markup imports rather than being handed to the DOCX loader, which is not an
        // HTML reader and would fail on bytes it cannot read as a package (FR-25).
        if (ImportMapping.IsMarkupPath(path) || ImportMapping.IsMarkdownPath(path))
        {
            var markup = new WordDocument(options);
            ImportMarkupText(markup, path, File.ReadAllText(path));
            return markup;
        }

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
        if (ImportMapping.IsMarkupPath(path) || ImportMapping.IsMarkdownPath(path))
        {
            var markup = new WordDocument(options ?? EngineOptions.Default);
            ImportMarkupText(markup, path, await File.ReadAllTextAsync(path, ct));
            return markup;
        }

        var bytes = await File.ReadAllBytesAsync(path, ct);
        return Load(new MemoryStream(bytes), options ?? EngineOptions.Default);
    }

    /// <summary>
    /// Reads the text a markup path holds into <paramref name="target"/>, choosing the
    /// importer by extension. A path and a markup string are both a <see cref="string"/>, so
    /// the extension is the only thing that tells the two formats apart — and
    /// <see cref="Load(Stream)"/> has none, which is why it stays .docx-only.
    /// </summary>
    private static void ImportMarkupText(WordDocument target, string path, string text)
    {
        var folder = Path.GetDirectoryName(Path.GetFullPath(path));
        if (ImportMapping.IsMarkdownPath(path))
        {
            MarkdownImporter.Import(target, text, folder);
        }
        else
        {
            HtmlImporter.Import(target, text, folder);
        }
    }

    private static WordDocument LoadInternal(IDocxLoader loader, Stream source, EngineOptions options)
    {
        var doc = new WordDocument(options);
        loader.Load(doc, source);
        return doc;
    }

    #region Load existing .pdf (reconstruction)

    /// <summary>
    /// Reconstructs a document from a PDF file (v7 §G.1). See
    /// <see cref="LoadPdf(string, EngineOptions)"/> for what the reconstruction cannot state.
    /// </summary>
    public static WordDocument LoadPdf(string path) => LoadPdf(path, EngineOptions.Default);

    /// <summary>
    /// Reconstructs a document from a PDF file using <paramref name="options"/>. This is a
    /// reconstruction from text positions, not a faithful round-trip: a PDF carries geometry,
    /// not layout semantics, so what the reconstruction cannot state is recorded here rather
    /// than papered over — consecutive paragraphs at one font size merge into a single
    /// paragraph (the two are geometrically identical); ruled tables recover through
    /// rule detection — a borderless table carries no evidence and stays text, a table
    /// spanning pages is two tables, and a one-row table stays text; 90°/270°-rotated
    /// text recovers as text — the rotation itself is
    /// not representable in the model — while upside-down and diagonal text is skipped,
    /// recorded; page margins
    /// keep the document defaults (they are not observable in the geometry); bold and italic are
    /// read from the font details (underline is not — a PDF draws it as a path, not a flag).
    /// Hyperlinks recover from link annotations onto their runs, lists from bullet/number
    /// glyph detection, and headings from a size-above-body heuristic. The page size and
    /// orientation are carried per page — a page whose size differs from the group before
    /// it ends that group with a section break carrying the ended geometry, and the
    /// document-global statement is the last page's. Fidelity
    /// is reported, not promised. The reader is the <see cref="EngineOptions.PdfImporter"/>
    /// strategy — the default is the internal PdfPig reconstruction; substitute your own by
    /// assigning that seam.
    /// </summary>
    /// <exception cref="ArgumentNullException">
    /// <paramref name="path"/> or <paramref name="options"/> is <see langword="null"/>.
    /// </exception>
    public static WordDocument LoadPdf(string path, EngineOptions options)
    {
        ArgumentNullException.ThrowIfNull(path);
        ArgumentNullException.ThrowIfNull(options);
        using var stream = File.OpenRead(path);
        return LoadPdfInternal(options.PdfImporter(), stream, options);
    }

    /// <summary>
    /// Reconstructs a document from a PDF stream (v7 §G.1). The limitations are the ones
    /// <see cref="LoadPdf(string, EngineOptions)"/> records — the reconstruction is the same.
    /// </summary>
    public static WordDocument LoadPdf(Stream source) => LoadPdf(source, EngineOptions.Default);

    /// <summary>
    /// Reconstructs a document from a PDF stream using <paramref name="options"/>. The
    /// limitations are the ones <see cref="LoadPdf(string, EngineOptions)"/> records — the
    /// reconstruction is the same.
    /// </summary>
    /// <exception cref="ArgumentNullException">
    /// <paramref name="source"/> or <paramref name="options"/> is <see langword="null"/>.
    /// </exception>
    public static WordDocument LoadPdf(Stream source, EngineOptions options)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(options);
        return LoadPdfInternal(options.PdfImporter(), source, options);
    }

    /// <summary>
    /// Reconstructs a document from a PDF file asynchronously (v7 §G.1). Reads the file
    /// bytes then delegates to <see cref="LoadPdf(Stream, EngineOptions)"/> — the
    /// reconstruction itself is synchronous (the reader has no async API); the async
    /// surface is the file read. The limitations are the ones
    /// <see cref="LoadPdf(string, EngineOptions)"/> records.
    /// </summary>
    /// <exception cref="ArgumentNullException">
    /// <paramref name="path"/> is <see langword="null"/>.
    /// </exception>
    public static async Task<WordDocument> LoadPdfAsync(
        string path, CancellationToken ct = default, EngineOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        var bytes = await File.ReadAllBytesAsync(path, ct);
        return LoadPdf(new MemoryStream(bytes), options ?? EngineOptions.Default);
    }

    private static WordDocument LoadPdfInternal(IPdfImporter importer, Stream source, EngineOptions options)
    {
        var doc = new WordDocument(options);
        importer.Import(doc, source);
        return doc;
    }

    #endregion

    #region Load HTML (FR-25)

    /// <summary>
    /// Imports an HTML file into a new <see cref="WordDocument"/>. The format is stated by
    /// the method's name, not read off the extension — <c>LoadHtml</c> reads the file as
    /// HTML whatever it is called.
    /// </summary>
    /// <param name="path">Path to the HTML file.</param>
    /// <remarks>
    /// A relative <c>src</c> resolves against this file's folder; nothing outside it is
    /// read, and no URL is fetched (FR-25 §6).
    /// </remarks>
    /// <exception cref="ArgumentNullException"><paramref name="path"/> is <see langword="null"/>.</exception>
    public static WordDocument LoadHtml(string path)
    {
        ArgumentNullException.ThrowIfNull(path);
        var doc = new WordDocument(EngineOptions.Default);
        HtmlImporter.Import(doc, File.ReadAllText(path), Path.GetDirectoryName(Path.GetFullPath(path)));
        return doc;
    }

    /// <summary>
    /// Imports HTML from <paramref name="source"/>. The stream is read with a BOM honoured
    /// and UTF-8 the fallback, and is left open.
    /// </summary>
    /// <param name="source">The stream carrying the HTML.</param>
    /// <exception cref="ArgumentNullException"><paramref name="source"/> is <see langword="null"/>.</exception>
    public static WordDocument LoadHtml(Stream source)
    {
        ArgumentNullException.ThrowIfNull(source);
        var doc = new WordDocument(EngineOptions.Default);
        HtmlImporter.Import(doc, source);
        return doc;
    }

    /// <summary>
    /// Imports HTML the caller already holds. <see cref="Load(string)"/> routes a
    /// <c>.html</c>/<c>.htm</c> path here; this is the overload for markup with no file
    /// behind it — a path and a markup string are both a <see cref="string"/>, and telling
    /// them apart by sniffing the content would be a silent fallback.
    /// </summary>
    /// <param name="html">The markup. Malformed markup imports best-effort.</param>
    /// <exception cref="ArgumentNullException"><paramref name="html"/> is <see langword="null"/>.</exception>
    public static WordDocument FromHtml(string html)
    {
        ArgumentNullException.ThrowIfNull(html);
        var doc = new WordDocument(EngineOptions.Default);
        HtmlImporter.Import(doc, html);
        return doc;
    }

    #endregion

    #region Load Markdown (FR-25)

    /// <summary>
    /// Imports a Markdown file into a new <see cref="WordDocument"/>. The format is stated by
    /// the method's name, not read off the extension — <c>LoadMarkdown</c> reads the file as
    /// Markdown whatever it is called.
    /// </summary>
    /// <param name="path">Path to the Markdown file.</param>
    /// <remarks>
    /// A relative image destination resolves against this file's folder; nothing outside it
    /// is read, and no URL is fetched (FR-25 §6).
    /// </remarks>
    /// <exception cref="ArgumentNullException"><paramref name="path"/> is <see langword="null"/>.</exception>
    public static WordDocument LoadMarkdown(string path)
    {
        ArgumentNullException.ThrowIfNull(path);
        var doc = new WordDocument(EngineOptions.Default);
        MarkdownImporter.Import(doc, File.ReadAllText(path), Path.GetDirectoryName(Path.GetFullPath(path)));
        return doc;
    }

    /// <summary>
    /// Imports Markdown from <paramref name="source"/>. The stream is read with a BOM honoured
    /// and UTF-8 the fallback, and is left open.
    /// </summary>
    /// <param name="source">The stream carrying the markup.</param>
    /// <exception cref="ArgumentNullException"><paramref name="source"/> is <see langword="null"/>.</exception>
    public static WordDocument LoadMarkdown(Stream source)
    {
        ArgumentNullException.ThrowIfNull(source);
        var doc = new WordDocument(EngineOptions.Default);
        MarkdownImporter.Import(doc, source);
        return doc;
    }

    /// <summary>
    /// Imports Markdown the caller already holds. <see cref="Load(string)"/> routes a
    /// <c>.md</c>/<c>.markdown</c> path here; this is the overload for markup with no file
    /// behind it.
    /// </summary>
    /// <param name="markdown">The markup.</param>
    /// <exception cref="ArgumentNullException"><paramref name="markdown"/> is <see langword="null"/>.</exception>
    public static WordDocument FromMarkdown(string markdown)
    {
        ArgumentNullException.ThrowIfNull(markdown);
        var doc = new WordDocument(EngineOptions.Default);
        MarkdownImporter.Import(doc, markdown);
        return doc;
    }

    #endregion

    /// <summary>Appends all elements from another <see cref="WordDocument"/> into this one.</summary>
    public void Append(WordDocument other)
    {
        ArgumentNullException.ThrowIfNull(other);
        _model.AppendFrom(other._model);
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
        => DocumentMerge.Merge(options, paths);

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
    public static Task<WordDocument> MergeAsync(EngineOptions options, params string[] paths)
        => DocumentMerge.MergeAsync(options, paths);

    #endregion

    /// <summary>
    /// Constructor carrying the document's strategies. Defaults to
    /// <see cref="EngineOptions.Default"/>; tests and callers may inject their own.
    /// </summary>
    internal WordDocument(EngineOptions? options = null)
    {
        _model = new DocumentModel();
        _options = options ?? EngineOptions.Default;
        _output = new DocumentOutput(_options);
    }

    /// <summary>Constructs a document over an existing model, for cloning.</summary>
    private WordDocument(DocumentModel model, EngineOptions options)
    {
        _model = model;
        _options = options;
        _output = new DocumentOutput(options);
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

        _model.Add(new WordParagraph(text ?? string.Empty) { HeadingLevel = level });
        return this;
    }

    /// <summary>Adds a body paragraph with the given text.</summary>
    public WordDocument AddParagraph(string text)
    {
        _model.Add(new WordParagraph(text ?? string.Empty));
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
        paragraph.CollapseFlatFormatting();
        _model.Add(paragraph);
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
        _model.Add(table);
        return this;
    }

    /// <summary>
    /// Adds a horizontal rule — a line that divides the document.
    /// </summary>
    /// <param name="weight">The line's weight in points.</param>
    /// <param name="color">The line's colour; <see langword="null"/> means black.</param>
    public WordDocument AddRule(double weight = WordRule.DefaultWeightPt, WordColor? color = null)
    {
        _model.Add(new WordRule { Weight = weight, Color = color });
        return this;
    }

    /// <summary>
    /// Adds a horizontal rule, configured through the lambda.
    /// </summary>
    public WordDocument AddRule(Action<WordRule> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var rule = new WordRule();
        configure(rule);
        _model.Add(rule);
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
        _model.HeaderContent = builder.Build();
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
        _model.FooterContent = builder.Build();
        return this;
    }

    #endregion

    #region Section break

    /// <summary>Starts a new section on a new page (a <see cref="WordSection"/> element).</summary>
    public WordDocument AddSection()
    {
        _model.Add(new WordSection());
        return this;
    }

    /// <summary>
    /// Starts a new section on a new page and states the setup of the section the break
    /// <em>ends</em> — the content before it — the way Word's own <c>w:sectPr</c> states
    /// the setup of the section above it.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The section states only the sides the setup states; every other side keeps
    /// answering to the document-global statement, so the pages around it do not move.
    /// The section after the last break carries no break of its own and is stated through
    /// <see cref="PageSetup(Action{PageSetup})"/>.
    /// </para>
    /// <para>
    /// A document whose third section is landscape therefore states the first two
    /// sections' setup at their breaks and the third through <see cref="PageSetup(Action{PageSetup})"/>:
    /// <c>AddSection(s =&gt; s.Portrait()).AddParagraph("…").AddSection(s =&gt; s.Portrait()).AddParagraph("…").PageSetup(p =&gt; p.Landscape())</c>.
    /// </para>
    /// </remarks>
    /// <param name="configure">Configures the setup of the section this break ends.</param>
    /// <returns>This document, for chaining.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="configure"/> is <see langword="null"/>.</exception>
    public WordDocument AddSection(Action<PageSetup> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var setup = new PageSetup();
        configure(setup);
        var section = new WordSection();
        setup.ApplyTo(section);
        _model.Add(section);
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
        _model.Add(paragraph);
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
        _model.DefineStyle(style);
        return this;
    }

    /// <summary>Configures document metadata (author, title, etc.).</summary>
    public WordDocument Properties(Action<WordProperties> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        configure(_model.Properties);
        return this;
    }

    /// <summary>The document metadata (author, title, etc.).</summary>
    public WordProperties PropertiesModel => _model.Properties;

    #endregion

    #region Images

    /// <summary>Adds an inline image from raw bytes.</summary>
    public WordDocument AddImage(byte[] data, string format)
    {
        _model.Add(new WordImage(data, format));
        return this;
    }

    /// <summary>Adds an inline image from raw bytes with optional dimensions.</summary>
    public WordDocument AddImage(byte[] data, string format, double? widthPt = null, double? heightPt = null)
    {
        _model.Add(new WordImage(data, format, widthPt, heightPt));
        return this;
    }

    /// <summary>Adds an inline image from a file path.</summary>
    public WordDocument AddImage(string path, double? widthPt = null)
    {
        ArgumentNullException.ThrowIfNull(path);
        var data = File.ReadAllBytes(path);
        // The format comes off the bytes' signature, not the extension — an
        // unrecognised file throws instead of being written as a broken PNG.
        return AddImage(data, WordImage.InferFormat(data), widthPt);
    }

    #endregion

    #region Hyperlinks

    /// <summary>Adds a hyperlink element.</summary>
    public WordDocument AddHyperlink(string text, string url)
    {
        _model.Add(new WordHyperlink(text, url));
        return this;
    }

    #endregion

    #region Lists

    /// <summary>Adds a bulleted list item.</summary>
    public WordDocument AddBullet(string text)
    {
        _model.Add(new WordListItem(text ?? string.Empty, isNumbered: false));
        return this;
    }

    /// <summary>Adds a numbered list item.</summary>
    public WordDocument AddNumber(string text)
    {
        _model.Add(new WordListItem(text ?? string.Empty, isNumbered: true));
        return this;
    }

    /// <summary>
    /// Adds a bulleted list item whose text and geometry the caller sets —
    /// <c>AddBullet(item =&gt; { item.Text = …; item.LeftIndent = 24; })</c> — instead of
    /// the template's fixed indent.
    /// </summary>
    public WordDocument AddBullet(Action<WordListItem> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var item = new WordListItem(string.Empty, isNumbered: false);
        configure(item);
        _model.Add(item);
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
        _model.Add(new WordFootnote(text));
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
        _model.Add(new WordEndnote(text));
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
        _model.Add(new WordComment(text));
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
        _model.Add(comment);
        return this;
    }

    #endregion

    #region Bulk accumulation

    /// <summary>
    /// Adds a collection of elements to the document. Used by high-level builders (e.g., CvStudio)
    /// to append their rendered output in bulk.
    /// </summary>
    public void AddElements(IEnumerable<WordElement> elements) => _model.AddRange(elements);

    /// <summary>
    /// Adds one element directly. Used by the loader, which reconstructs a document
    /// element by element.
    /// </summary>
    internal void AddElement(WordElement element) => _model.Add(element);

    #endregion

    #region Synchronous I/O

    /// <summary>
    /// Writes the document to the path stored by <see cref="Create(string)"/>, routing by extension.
    /// </summary>
    public void Save() => _output.Save(this);

    /// <summary>Writes to <paramref name="path"/>, routing by (case-insensitive) extension.</summary>
    public void SaveAs(string path) => _output.SaveAs(this, path);

    /// <summary>Forces a PDF export to <paramref name="path"/>, regardless of extension.</summary>
    public void SavePdf(string path) => _output.SavePdf(this, path);

    #endregion

    #region Asynchronous I/O

    /// <summary>
    /// Writes the document to the path stored by <see cref="Create(string)"/> asynchronously,
    /// routing by extension.
    /// </summary>
    public Task SaveAsync() => _output.SaveAsync(this);

    /// <summary>Writes to <paramref name="path"/> asynchronously, routing by (case-insensitive) extension.</summary>
    public Task SaveAsAsync(string path) => _output.SaveAsAsync(this, path);

    /// <summary>Forces an asynchronous PDF export to <paramref name="path"/>, regardless of extension.</summary>
    public Task SavePdfAsync(string path) => _output.SavePdfAsync(this, path);

    #endregion

    #region Conversion

    /// <summary>
    /// Converts the document to a standalone HTML5 document (v7 Phase F). No file is written;
    /// the HTML comes back as a string. Works on a built document and on one loaded from disk alike.
    /// </summary>
    /// <remarks>
    /// <para>
    /// <b>Carried:</b> headings (levels clamped to <c>h1</c>–<c>h6</c>), paragraphs and their
    /// alignment, run emphasis (bold, italic, underline, strike, highlight, colour), tables
    /// (including spans and cell shading), lists, rules, hyperlinks, images (as data URIs),
    /// document-global header/footer (as <c>&lt;header&gt;</c>/<c>&lt;footer&gt;</c>), and the
    /// title/author/keywords properties (as <c>&lt;title&gt;</c>/<c>&lt;meta&gt;</c>).
    /// </para>
    /// <para>
    /// <b>Carried as inline markers</b> — the elements with no HTML page equivalent, rendered
    /// the same way the PDF path renders them: fields as placeholders, footnotes/endnotes,
    /// comments, revisions, content controls and table-of-contents placeholders as inline text.
    /// </para>
    /// <para>
    /// <b>Dropped:</b> the watermark and section breaks carry no HTML page model (section
    /// breaks emit a <c>page-break-before</c> div, which only a print stylesheet acts on).
    /// </para>
    /// </remarks>
    public string ToHtml() => HtmlConverter.Convert(_model);

    /// <summary>
    /// Converts the document to Markdown (v7 Phase F). No file is written; the Markdown
    /// comes back as a string. Works on a built document and on one loaded from disk alike.
    /// </summary>
    /// <remarks>
    /// <para>
    /// <b>Carried:</b> headings (clamped to six levels), paragraphs, run emphasis (bold,
    /// italic, strike), tables as pipe tables (the first row is the header), lists, rules,
    /// hyperlinks and images (as data URIs).
    /// </para>
    /// <para>
    /// <b>Carried as inline markers:</b> fields, footnotes/endnotes, comments, revisions,
    /// content controls and TOC placeholders — the same rule the HTML and PDF paths follow.
    /// </para>
    /// <para>
    /// <b>Dropped:</b> Markdown states less than HTML by design — alignment, colour,
    /// highlight, underline, cell spans, page orientation, headers/footers and section
    /// breaks have no Markdown equivalent and do not appear. This is a statement of the
    /// format, not an oversight.
    /// </para>
    /// </remarks>
    public string ToMarkdown() => MarkdownConverter.Convert(_model);

    /// <summary>
    /// Draws the document as images (v7 §G.2), one per page. No file is written; the PNG
    /// bytes come back in document order. Works on a built document and on one loaded from
    /// disk alike.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The images are the PDF engine's own pages, rasterised: the same layout composes
    /// them, the same renderer draws them, so a page and its PDF cannot disagree about
    /// where the text goes. A document that mixes orientations gets images of the
    /// different sizes, and the watermark, headers, footers and page numbering are drawn
    /// as they are on the page.
    /// </para>
    /// <para>
    /// <b>Limitation:</b> one pixel per point — a page is drawn at the size the model
    /// states in points, so an A4 page becomes a 595×842 PNG. That is a preview, not a
    /// print raster; a caller that wants more resolution scales the PNG or renders a
    /// document whose points are larger. No format or resolution parameter is offered
    /// until a caller asks for one.
    /// </para>
    /// </remarks>
    /// <returns>
    /// One PNG per page, in document order. An empty document composes into one page and
    /// comes back with one image.
    /// </returns>
    /// <exception cref="InvalidOperationException">
    /// Skia refused to create a surface for a page — the platform ran out of memory or the
    /// size is not drawable.
    /// </exception>
    public IReadOnlyList<byte[]> ToImages() => SkiaImageExporter.ToImages(this);

    #endregion

    #region Template

    /// <summary>
    /// Replaces all occurrences of the template token <c>"{{<paramref name="key"/>}}" </c> in
    /// paragraph text with <paramref name="value"/>. Returns <c>this</c> for chaining.
    /// </summary>
    public WordDocument Replace(string key, string? value)
    {
        TokenReplacer.Replace(this, key, value);
        return this;
    }

    /// <summary>
    /// Reports what this document contains — the tokens it binds, the loops it repeats over
    /// and the conditionals it tests — so a caller can check its data before rendering.
    /// </summary>
    public TemplateSchema InspectTemplate() => TemplateEngine.Inspect(this);

    /// <summary>
    /// Fills this document from <paramref name="data"/>: expands <c>{{#each}}</c> and
    /// <c>{{#if}}</c> blocks and resolves <c>{{Token}}</c> values by property name.
    /// Returns <c>this</c> for chaining.
    /// </summary>
    /// <remarks>
    /// A token whose name nothing in <paramref name="data"/> declares is left in place, so
    /// an unbound name stays visible rather than disappearing silently.
    /// </remarks>
    public WordDocument ApplyTemplate(object data)
    {
        var expanded = TemplateEngine.Expand(this, _model.Elements, data);
        _model.SetElements(expanded);
        return this;
    }

    /// <summary>
    /// A copy of <paramref name="elements"/>. The template layer clones a block body once
    /// per repetition and needs somewhere to put the copies; routing the clone through here
    /// keeps that layer from naming a model type.
    /// </summary>
    internal IReadOnlyList<WordElement> CloneElements(IReadOnlyList<WordElement> elements)
    {
        ArgumentNullException.ThrowIfNull(elements);
        var scratch = new DocumentModel();
        foreach (var element in elements)
            element.ApplyTo(scratch);
        return scratch.Elements;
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

        new BatchRenderer(this, extension).Render(records, fill, outputPath);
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

        await new BatchRenderer(this, extension).RenderAsync(records, fill, outputPath);
    }

    /// <summary>Redacts paragraph/bullet text matching the selector.</summary>
    public WordDocument Redact(Func<string, bool> selector)
    {
        ArgumentNullException.ThrowIfNull(selector);
        _options.Redactor().Redact(this, selector);
        return this;
    }

    /// <summary>
    /// Divides this document into one document per section. The section breaks themselves
    /// are not carried across; only content is, so styles and page content stay with this
    /// document.
    /// </summary>
    public IReadOnlyList<WordDocument> SplitBySection() => DocumentSplitter.SplitBySection(this);

    /// <summary>
    /// Reports how this document differs from <paramref name="other"/>. The result is a
    /// report, not a document — see <see cref="DocumentComparison"/>.
    /// </summary>
    public DocumentComparison CompareWith(WordDocument other) => DocumentCompare.Compare(this, other);

    /// <summary>
    /// Resolves every tracked change by accepting it: insertions become ordinary content
    /// and deletions disappear.
    /// </summary>
    public WordDocument AcceptTrackedChanges()
    {
        TrackedChanges.AcceptAll(this);
        return this;
    }

    /// <summary>
    /// Resolves every tracked change by rejecting it: insertions disappear and deletions
    /// become ordinary content.
    /// </summary>
    public WordDocument RejectTrackedChanges()
    {
        TrackedChanges.RejectAll(this);
        return this;
    }

    /// <summary>
    /// A new document carrying a copy of this one's content and the same strategies.
    /// The batch renderer clones once per record.
    /// </summary>
    internal WordDocument CloneContent() => new(_model.CloneContent(), _options);

    #endregion

    /// <summary>Reserved for future resource cleanup; a no-op today.</summary>
    public void Dispose() { }
}