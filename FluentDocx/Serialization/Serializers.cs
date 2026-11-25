namespace FluentDocx.Serialization;

/// <summary>
/// DI-free wiring for v1: the two default serializers as shared instances.
/// A later version can swap these via DI without touching the public API.
/// </summary>
public static class Serializers
{
    /// <summary>The default <see cref="IDocxSerializer"/> (Open XML SDK).</summary>
    public static IDocxSerializer Docx { get; } = new OpenXmlDocxSerializer();

    /// <summary>The default <see cref="IPdfExporter"/> (QuestPDF).</summary>
    public static IPdfExporter Pdf { get; } = new QuestPdfExporter();
}
