using System.IO;

namespace FluentDocx.Abstractions;

/// <summary>
/// Contract for rendering a document to various output formats.
/// Follows the Strategy pattern — different renderers can be swapped.
/// </summary>
public interface IRenderer
{
    /// <summary>Render the document to PDF.</summary>
    void RenderPdf(object document, Stream target);

    /// <summary>Render the document to an image (PNG/JPEG).</summary>
    void RenderImage(object document, Stream target, string format);
}
