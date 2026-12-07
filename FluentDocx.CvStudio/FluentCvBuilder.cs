using FluentDocx.Model;
using FluentDocx.CvStudio.Layout;
using FluentDocx.CvStudio.Theme;
using FluentDocx.CvStudio.Model;

namespace FluentDocx.CvStudio;

/// <summary>
/// Fluent entry point for building a CV/resume <see cref="WordDocument"/> from a data model.
/// </summary>
/// <remarks>
/// All methods return <c>this</c for chaining. Use <see cref="For(CvDataModel)"/> to configure an existing model,
/// or <see cref="Create()"/> for a blank canvas populated through builder methods.
/// </remarks>
public sealed class FluentCvBuilder
{
    private readonly CvDataModel _model;
    private CvTheme? _theme;
    private CvLayoutConfig _config = new();

    /// <summary>Creates a builder from an existing CV data model.</summary>
    public static FluentCvBuilder For(CvDataModel model)
    {
        ArgumentNullException.ThrowIfNull(model);
        return new FluentCvBuilder(model);
    }

    /// <summary>Creates a blank builder with no data model (build sections manually).</summary>
    public static FluentCvBuilder Create() => new(new CvDataModel());

    private FluentCvBuilder(CvDataModel model) => _model = model;

    #region Profile Convenience Helpers

    /// <summary>Sets the candidate's first and last name.</summary>
    public FluentCvBuilder Name(string firstName, string lastName)
    {
        _model.FirstName = firstName ?? string.Empty;
        _model.LastName = lastName ?? string.Empty;
        return this;
    }

    /// <summary>Sets only the first name (useful for one-name CVs).</summary>
    public FluentCvBuilder FirstName(string firstName)
    {
        _model.FirstName = firstName ?? string.Empty;
        return this;
    }

    /// <summary>Sets the candidate's job title / headline.</summary>
    public FluentCvBuilder Title(string title)
    {
        _model.Title = title ?? string.Empty;
        return this;
    }

    /// <summary>Sets a short professional summary paragraph.</summary>
    public FluentCvBuilder Summary(string summary)
    {
        _model.Summary = summary ?? string.Empty;
        return this;
    }

    #endregion

    #region Section Builders — Simple Overloads

    /// <summary>Adds a single-line contact entry (label + value).</summary>
    public FluentCvBuilder Contact(string label, string value)
    {
        _model.Contacts.Add(new CvContactItem(label, value));
        return this;
    }

    /// <summary>Adds a single-line contact entry with an optional hyperlink.</summary>
    public FluentCvBuilder Contact(string label, string value, string? hyperlink)
    {
        _model.Contacts.Add(new CvContactItem(label, value) { Hyperlink = hyperlink });
        return this;
    }

    #endregion

    #region Section Builders — Full Configure Overloads

    /// <summary>Adds an experience entry. Configures the model via action.</summary>
    public FluentCvBuilder Experience(Action<CvExperience> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var exp = new CvExperience();
        configure(exp);
        _model.Experiences.Add(exp);
        return this;
    }

    /// <summary>Adds an education entry. Configures the model via action.</summary>
    public FluentCvBuilder Education(Action<CvEducation> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var edu = new CvEducation();
        configure(edu);
        _model.Education.Add(edu);
        return this;
    }

    /// <summary>Adds a skill category with named skills. Configures via action.</summary>
    public FluentCvBuilder Skills(Action<CvSkillCategory> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var cat = new CvSkillCategory();
        configure(cat);
        _model.SkillCategories.Add(cat);
        return this;
    }

    /// <summary>Adds a language entry.</summary>
    public FluentCvBuilder Language(string name, CvProficiencyLevel level = CvProficiencyLevel.Beginner)
    {
        var lang = new CvLanguage { Name = name, Level = level };
        _model.Languages.Add(lang);
        return this;
    }

    /// <summary>Adds a project entry. Configures the model via action.</summary>
    public FluentCvBuilder Project(Action<CvProject> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var proj = new CvProject();
        configure(proj);
        _model.Projects.Add(proj);
        return this;
    }

    /// <summary>Adds a certification entry. Configures the model via action.</summary>
    public FluentCvBuilder Certification(Action<CvCertification> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var cert = new CvCertification();
        configure(cert);
        _model.Certifications.Add(cert);
        return this;
    }

    /// <summary>Adds an interest or hobby. One call per line.</summary>
    public FluentCvBuilder Interest(string interest)
    {
        _model.Interests.Add(interest ?? string.Empty);
        return this;
    }

    /// <summary>
    /// Sets the words the CV's section headers carry.
    /// </summary>
    /// <remarks>
    /// A renderer that hardcoded its labels could only ever produce one language. A label
    /// left unset leaves its section without a header; the section's content still renders.
    /// </remarks>
    public FluentCvBuilder SectionLabels(Action<CvSectionLabels> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        configure(_model.Labels);
        return this;
    }

    #endregion

    #region Layout & Theme API

    /// <summary>Sets the layout preset for this CV.</summary>
    public FluentCvBuilder Layout(CvLayoutPreset preset)
    {
        _config.Preset = preset;
        return this;
    }

    /// <summary>Sets a custom theme. Default: <see cref="CvThemes.ReferenceTemplate"/>.</summary>
    public FluentCvBuilder Theme(CvTheme theme)
    {
        _theme = theme ?? throw new ArgumentNullException(nameof(theme));
        return this;
    }

    /// <summary>Sets the spacing density. Applies preset margin/spacing values.</summary>
    public FluentCvBuilder Density(CvSpacing density)
    {
        _config.ApplyDensity(density);
        return this;
    }

    #endregion

    #region Avatar

    /// <summary>Sets an avatar from a file path.</summary>
    public FluentCvBuilder WithAvatar(string imagePath, CvAvatarFit fit = CvAvatarFit.Cover)
    {
        ArgumentNullException.ThrowIfNull(imagePath);
        _model.AvatarPath = imagePath;
        _config.ShowAvatar = true;
        _config.AvatarFit = fit;

        if (_model.AvatarFormat is null)
        {
            var ext = Path.GetExtension(imagePath).TrimStart('.').ToLowerInvariant();
            _model.AvatarFormat = IsImageExt(ext) ? ext : "png";
        }

        return this;
    }

    /// <summary>Sets an avatar from raw bytes.</summary>
    public FluentCvBuilder WithAvatar(byte[] data, string format, CvAvatarFit fit = CvAvatarFit.Cover)
    {
        ArgumentNullException.ThrowIfNull(data);
        _model.AvatarBytes = data;
        _model.AvatarFormat = format ?? "png";
        _config.ShowAvatar = true;
        _config.AvatarFit = fit;
        return this;
    }

    #endregion

    /// <summary>
    /// Builds the CV as a <see cref="WordDocument"/>.
    /// Dispatches to the appropriate layout renderer via strategy pattern.
    /// </summary>
    public WordDocument Build()
    {
        var doc = WordDocument.Create();

        // Default to reference template theme if not set.
        var theme = _theme ?? CvThemes.ReferenceTemplate();
        var config = _config;

        // Resolve the renderer (strategy pattern — open/closed).
        ILayoutRenderer? renderer = ResolveRenderer(config.Preset);
        if (renderer is null)
            throw new InvalidOperationException(
                $"Layout preset '{config.Preset}' has no renderer. FluentDocx.CvStudio implements " +
                $"{string.Join(", ", Enum.GetNames<CvLayoutPreset>())}; an out-of-range preset value " +
                $"is the only way to reach this.");

        var elements = new List<WordElement>();
        renderer.Render(_model, theme, config, elements);

        doc.AddElements(elements);

        return doc;
    }

    private static ILayoutRenderer? ResolveRenderer(CvLayoutPreset preset) => preset switch
    {
        CvLayoutPreset.ReferenceTemplate => new ReferenceTemplateLayout(),
        CvLayoutPreset.SectionedTemplate => new SectionedTemplateLayout(),
        CvLayoutPreset.TimelineTemplate  => new TimelineTemplateLayout(),
        _                                => null,
    };

    private static bool IsImageExt(string ext) =>
        ext == "png" || ext == "jpg" || ext == "jpeg" || ext == "gif" || ext == "bmp" || ext == "webp";
}
