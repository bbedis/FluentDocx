using FluentDocx.Abstractions;

namespace FluentDocx.Serialization;

/// <summary>
/// DI-free wiring for v1: the two default serializers as factory properties.
/// Override these before document construction to swap serializers without
/// touching any public API surface. Tests can inject fakes via the internal ctor.
/// </summary>
public static class Serializers
{
    /// <summary>The default <see cref="Abstractions.IDocxSerializer"/> (Open XML SDK).</summary>
    public static Func<Abstractions.IDocxSerializer> Docx { get; set; } = () => CreateDocx();

    /// <summary>The default <see cref="Abstractions.IPdfExporter"/> (QuestPDF).</summary>
    public static Func<Abstractions.IPdfExporter> Pdf { get; set; } = () => CreatePdf();

    /// <summary>The default <see cref="Abstractions.IDocxLoader"/> (reads .docx streams via Open XML SDK).</summary>
    public static Func<Abstractions.IDocxLoader> DocxLoader { get; set; } = () => new OpenXmlDocxLoader();

    /// <summary>The default <see cref="Abstractions.IDocxRedactor"/> (exact-match redaction).</summary>
    public static Func<Abstractions.IDocxRedactor> Redactor { get; set; } = () => new ExactMatchRedactor();

    private static IDocxSerializer CreateDocx() => new OpenXmlDocxSerializer();
    private static IPdfExporter    CreatePdf()   => new QuestPdfExporter();
}
