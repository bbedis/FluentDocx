using FluentDocx.Model;
using FluentDocx.CvStudio.Layout;
using FluentDocx.CvStudio.Theme;
using FluentDocx.CvStudio.Model;

namespace FluentDocx.CvStudio;

/// <summary>
/// One-liner static helper for generating CV/resume documents from a data model.
/// </summary>
/// <remarks>
/// <para>
/// This is the simplest entry point: no fluent API needed, just pass a model and call <c>Save()</c>.
/// Uses the <see cref="CvLayoutPreset.ReferenceTemplate"/> layout and <see cref="CvThemes.Navy()"/> theme by default.
/// </para>
/// <example>
/// <code>
/// var data = new CvDataModel { FirstName = "John", LastName = "Doe", Title = "Software Engineer" };
/// var doc = CvTemplateEngine.RenderAsDocument(data);
/// doc.Save("resume.docx");
/// </code>
/// </example>
public static class CvTemplateEngine
{
    /// <summary>
    /// Renders the given data model as a <see cref="WordDocument"/> using default layout and theme.
    /// </summary>
    /// <param name="model">The CV data to render. Cannot be null.</param>
    /// <returns>A populated <see cref="WordDocument"/> ready for save.</returns>
    public static WordDocument RenderAsDocument(CvDataModel model)
    {
        ArgumentNullException.ThrowIfNull(model);
        return FluentCvBuilder.For(model).Build();
    }

    /// <summary>
    /// Renders with a specific theme override while keeping default layout.
    /// </summary>
    /// <param name="model">The CV data to render.</param>
    /// <param name="theme">Theme to use instead of the default navy theme.</param>
    public static WordDocument RenderAsDocument(CvDataModel model, CvTheme theme)
    {
        ArgumentNullException.ThrowIfNull(model);
        return FluentCvBuilder.For(model).Theme(theme).Build();
    }

    /// <summary>
    /// Renders with a specific layout preset and default theme.
    /// </summary>
    /// <param name="model">The CV data to render.</param>
    /// <param name="preset">Layout preset to use instead of the default reference template.</param>
    public static WordDocument RenderAsDocument(CvDataModel model, CvLayoutPreset preset)
    {
        ArgumentNullException.ThrowIfNull(model);
        return FluentCvBuilder.For(model).Layout(preset).Build();
    }

    /// <summary>
    /// Renders with both theme and layout overrides.
    /// </summary>
    /// <param name="model">The CV data to render.</param>
    /// <param name="theme">Theme override (use null for default).</param>
    /// <param name="preset">Layout preset override (use null for default).</param>
    public static WordDocument RenderAsDocument(CvDataModel model, CvTheme? theme, CvLayoutPreset preset)
    {
        ArgumentNullException.ThrowIfNull(model);
        var builder = FluentCvBuilder.For(model).Layout(preset);
        if (theme is not null)
            builder.Theme(theme);
        return builder.Build();
    }
}
