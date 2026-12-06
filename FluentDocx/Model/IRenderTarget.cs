namespace FluentDocx.Model;

/// <summary>
/// The surface an element is rendered onto.
/// </summary>
/// <remarks>
/// <para>
/// The model declares this and knows nothing about it. It exists so that <c>Model/</c> never
/// has to name a layout library: the DOCX serializer builds a package and has no surface to
/// render onto, so it passes <see langword="null"/>; the PDF exporter passes a target backed
/// by its own layout container.
/// </para>
/// <para>
/// It carries no members on purpose. The operations a renderer needs belong to the renderer's
/// engine, not to the model — declaring them here would mean restating that engine's container
/// API in domain terms, for no caller's benefit. An exporter that renders through an engine
/// implements this over its container and recovers it in its own visitor, so the downcast stays
/// in the layer that already names the engine rather than leaking into the model.
/// </para>
/// </remarks>
internal interface IRenderTarget
{
}