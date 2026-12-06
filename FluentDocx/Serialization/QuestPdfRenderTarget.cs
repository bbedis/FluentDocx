using QuestPDF.Infrastructure;

namespace FluentDocx.Serialization;

/// <summary>
/// An <see cref="Model.IRenderTarget"/> backed by a QuestPDF layout container — the PDF
/// exporter's answer to the model's render-target abstraction.
/// </summary>
/// <remarks>
/// The container is reachable only from this layer. That is the point: the model hands out
/// <see cref="Model.IRenderTarget"/> and never sees a QuestPDF type, while the exporter that
/// does name QuestPDF can get its container back.
/// </remarks>
internal sealed class QuestPdfRenderTarget(IContainer container) : Model.IRenderTarget
{
    /// <summary>The layout container that elements are rendered into.</summary>
    public IContainer Container { get; } = container;
}