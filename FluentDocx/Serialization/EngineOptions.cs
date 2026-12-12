namespace FluentDocx.Serialization;

/// <summary>
/// The strategies a <see cref="Model.WordDocument"/> uses to read, write and redact.
/// Passed to the factory methods (<c>Create</c>, <c>Load</c>, <c>Merge</c>) and held by the
/// document for its lifetime.
/// </summary>
/// <remarks>
/// <para>
/// This replaces a <c>public static</c> holder of settable <c>Func&lt;&gt;</c> properties. That
/// holder was process-global and unsynchronized, so an engine with that surface could not be
/// dropped into two applications at once — whoever set it last won for every consumer in the
/// process. It was also inconsistent: the <see cref="IDocxSerializer"/> was captured into a
/// document's constructor while the <see cref="IDocxLoader"/> was read at call time, so setting
/// one affected existing documents and setting the other did not. Two access paths, two
/// behaviours, one API.
/// </para>
/// <para>
/// Configuration is now per document. Two documents built from different options do not
/// interfere, and a document's strategies cannot change underneath it.
/// </para>
/// </remarks>
/// <example>
/// <code>
/// var options = EngineOptions.Default with { Docx = () => mySerializer };
/// using var doc = WordDocument.Create(options);
/// </code>
/// </example>
public sealed record EngineOptions
{
    /// <summary>
    /// Produces the <see cref="IDocxSerializer"/> that writes <c>.docx</c>.
    /// Default: <see cref="OpenXmlDocxSerializer"/>.
    /// </summary>
    public Func<IDocxSerializer> Docx { get; init; } = () => new OpenXmlDocxSerializer();

    /// <summary>
    /// Produces the <see cref="IPdfExporter"/> that writes <c>.pdf</c>.
    /// Default: <see cref="SkiaPdfExporter"/> — the Skia layout engine, which renders the
    /// model the way Word shows it rather than re-flowing it.
    /// </summary>
    public Func<IPdfExporter> Pdf { get; init; } = () => new SkiaPdfExporter();

    /// <summary>
    /// Produces the <see cref="IDocxLoader"/> that reads an existing <c>.docx</c>.
    /// Default: <see cref="OpenXmlDocxLoader"/>.
    /// </summary>
    public Func<IDocxLoader> DocxLoader { get; init; } = () => new OpenXmlDocxLoader();

    /// <summary>
    /// Produces the <see cref="IPdfImporter"/> that reads an existing <c>.pdf</c> back into
    /// the model (v7 §G.1). Default: the internal PdfPig reconstruction. The implementation
    /// is internal — assign this seam to substitute your own importer (another library, or
    /// one this project ships later) without changing <c>WordDocument.LoadPdf</c>.
    /// </summary>
    public Func<IPdfImporter> PdfImporter { get; init; } = () => new PdfPigImporter();

    /// <summary>
    /// Produces the <see cref="IDocxRedactor"/> that clears text matching a selector.
    /// Default: <see cref="ExactMatchRedactor"/>.
    /// </summary>
    public Func<IDocxRedactor> Redactor { get; init; } = () => new ExactMatchRedactor();

    /// <summary>
    /// The default configuration: Open XML for <c>.docx</c>, Skia for <c>.pdf</c>,
    /// exact-match redaction.
    /// </summary>
    public static EngineOptions Default { get; } = new();
}