namespace FluentDocx.Serialization;

/// <summary>
/// The default serializer/exporter wiring, held as factory properties.
/// Override these before document construction to swap an implementation without
/// touching any public API surface. Tests can inject fakes via the internal ctor.
/// </summary>
/// <remarks>
/// Each factory is typed on the concrete strategy interface rather than on a
/// type-erased stand-in, so a substituted implementation needs no cast at the call site.
/// The mutability of these properties is addressed separately — see the v7 plan, §B.1.
/// </remarks>
public static class Serializers
{
    /// <summary>The default <see cref="IDocxSerializer"/> (Open XML SDK).</summary>
    public static Func<IDocxSerializer> Docx { get; set; } = CreateDocx;

    /// <summary>The default <see cref="IPdfExporter"/> (QuestPDF).</summary>
    public static Func<IPdfExporter> Pdf { get; set; } = CreatePdf;

    /// <summary>The default <see cref="IDocxLoader"/> (reads .docx streams via Open XML SDK).</summary>
    public static Func<IDocxLoader> DocxLoader { get; set; } = () => new OpenXmlDocxLoader();

    /// <summary>The default <see cref="IDocxRedactor"/> (exact-match redaction).</summary>
    public static Func<IDocxRedactor> Redactor { get; set; } = () => new ExactMatchRedactor();

    private static IDocxSerializer CreateDocx() => new OpenXmlDocxSerializer();
    private static IPdfExporter CreatePdf() => new QuestPdfExporter();
}