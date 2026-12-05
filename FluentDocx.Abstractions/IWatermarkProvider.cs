using System.IO;

namespace FluentDocx.Abstractions;

/// <summary>
/// Contract for adding watermarks to documents.
/// </summary>
public interface IWatermarkProvider
{
    /// <summary>Adds a text watermark to the document.</summary>
    void AddWatermark(object document, string text, string? fontName = null, double? fontSize = null);

    /// <summary>Removes any existing watermark from the document.</summary>
    void RemoveWatermark(object document);
}
