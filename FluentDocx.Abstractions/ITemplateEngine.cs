using System.IO;

namespace FluentDocx.Abstractions;

/// <summary>
/// Contract for a template engine that fills templates with data.
/// Supports placeholder replacement, conditional sections, and loops.
/// </summary>
public interface ITemplateEngine
{
    /// <summary>
    /// Renders a template document with the given data model.
    /// </summary>
    /// <param name="template">The template document to render.</param>
    /// <param name="data">The data model to fill into the template.</param>
    /// <param name="target">Stream to write the rendered document to.</param>
    void Render(object template, object data, Stream target);
}
