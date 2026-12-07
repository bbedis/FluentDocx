using FluentDocx.Model;
using FluentDocx.CvStudio.Model;
using FluentDocx.CvStudio.Theme;

namespace FluentDocx.CvStudio.Layout;

/// <summary>
/// A CV with the name beside its contact details, a full-width summary, and a two-column
/// body whose entries are marked with timeline dots.
/// </summary>
/// <remarks>
/// <para>
/// The supplied template places all of this on one anchored group spanning the page —
/// 120 shapes, 80 text boxes and 40 vector paths, every one of them at a coordinate. The
/// engine has no coordinates, so this renders the same reading order and the same section
/// structure in flow. It reads as the same design; it is not the same file. See §D2.4.
/// </para>
/// <para>
/// The timeline is dots without a connecting line. A vertical line is not reachable today:
/// the rule is horizontal, and a cell border draws all four sides of a cell.
/// </para>
/// <para>
/// A section renders when it has content, and its header follows only when a label was
/// given — the same rule <see cref="SectionedTemplateLayout"/> follows, so leaving a label
/// out never costs the caller their content.
/// </para>
/// </remarks>
internal sealed class TimelineTemplateLayout : ILayoutRenderer
{
    /// <summary>The marker a timeline entry carries.</summary>
    private const string Dot = "●";

    /// <summary>The fraction of the name row the name takes; the contact details take the rest.</summary>
    private const double NameFraction = 0.5;

    /// <inheritdoc />
    public void Render(CvDataModel model, CvTheme theme, CvLayoutConfig config, ICollection<WordElement> elements)
    {
        var name = NameLines(model, theme, config);
        var contact = ContactLines(model, theme, config);

        // With no contact details there is nothing for the name to sit beside, so it stands
        // alone rather than in a row with an empty cell.
        if (contact.Count == 0)
        {
            foreach (var paragraph in name)
                elements.Add(paragraph);
        }
        else
        {
            elements.Add(TwoColumnRow(name, contact, config, NameFraction));
        }

        // The template carries no header above its summary, so none is emitted.
        if (!string.IsNullOrWhiteSpace(model.Summary))
            elements.Add(CvText.Body(model.Summary, theme, config));

        if (BodyColumns(model, theme, config) is { } body)
            elements.Add(body);
    }

    #region Name and contact

    /// <summary>
    /// The name, one line per part — the template sets its first and last name separately.
    /// </summary>
    private static List<WordElement> NameLines(CvDataModel model, CvTheme theme, CvLayoutConfig config)
    {
        var name = new List<WordElement>();

        if (!string.IsNullOrWhiteSpace(model.FirstName))
            name.Add(CvText.Name(model.FirstName, theme, config));

        if (!string.IsNullOrWhiteSpace(model.LastName))
            name.Add(CvText.Name(model.LastName, theme, config));

        if (name.Count == 0)
            name.Add(CvText.Name("Your Name", theme, config));

        return name;
    }

    /// <summary>The contact details, one line each.</summary>
    private static List<WordParagraph> ContactLines(CvDataModel model, CvTheme theme, CvLayoutConfig config)
        => model.Contacts
            .Where(item => !string.IsNullOrWhiteSpace(item.Value))
            .Select(item => CvText.Body(item.Value, theme, config))
            .ToList();

    #endregion

    #region Body

    /// <summary>
    /// The two-column body: the left column carries formation, skills, languages and
    /// interests; the right carries experience.
    /// </summary>
    private static WordTable? BodyColumns(CvDataModel model, CvTheme theme, CvLayoutConfig config)
    {
        var left = new List<WordElement>();
        AppendSection(left, theme, config, model.Labels.Education, model.Education, RenderEducation);
        AppendSection(left, theme, config, model.Labels.Skills, model.SkillCategories, RenderSkills);
        AppendSection(left, theme, config, model.Labels.Languages, model.Languages, RenderLanguages);
        AppendSection(left, theme, config, model.Labels.Interests, model.Interests, RenderInterests);

        var right = new List<WordElement>();
        AppendSection(right, theme, config, model.Labels.Experience, model.Experiences, RenderExperience);

        if (left.Count == 0 && right.Count == 0)
            return null;

        return TwoColumnRow(left, right, config, config.ColumnSplitRatio);
    }

    /// <summary>
    /// Appends one section — a rule, its header when it has one, then its entries.
    /// </summary>
    private static void AppendSection<T>(
        ICollection<WordElement> elements,
        CvTheme theme,
        CvLayoutConfig config,
        string? label,
        IReadOnlyList<T> entries,
        Action<T, CvTheme, CvLayoutConfig, ICollection<WordElement>> render)
    {
        if (entries.Count == 0)
            return;

        if (label is not null)
            elements.Add(CvText.Header(label, theme, config));

        foreach (var entry in entries)
            render(entry, theme, config, elements);
    }

    private static void RenderEducation(
        CvEducation education, CvTheme theme, CvLayoutConfig config, ICollection<WordElement> elements)
    {
        var title = CvText.FirstText(education.Degree, education.Institution);
        if (title.Length > 0)
            elements.Add(Marked(title, theme, config));

        var date = CvText.DateRange(education.StartDate, education.EndDate);
        if (date.Length > 0)
            elements.Add(CvText.Muted(date, theme, config));

        if (!string.IsNullOrWhiteSpace(education.Institution) && education.Institution != title)
            elements.Add(CvText.Body(education.Institution, theme, config));

        if (!string.IsNullOrWhiteSpace(education.Location))
            elements.Add(CvText.Muted(education.Location, theme, config));
    }

    private static void RenderExperience(
        CvExperience experience, CvTheme theme, CvLayoutConfig config, ICollection<WordElement> elements)
    {
        var title = CvText.FirstText(experience.Role, experience.Company);
        if (title.Length > 0)
            elements.Add(Marked(title, theme, config));

        var date = CvText.DateRange(experience.StartDate, experience.EndDate);
        if (date.Length > 0)
            elements.Add(CvText.Muted(date, theme, config));

        if (!string.IsNullOrWhiteSpace(experience.Company) && experience.Company != title)
            elements.Add(CvText.Body(experience.Company, theme, config));

        if (!string.IsNullOrWhiteSpace(experience.Location))
            elements.Add(CvText.Muted(experience.Location, theme, config));

        foreach (var achievement in experience.Achievements)
        {
            if (string.IsNullOrWhiteSpace(achievement))
                continue;

            var bullet = CvText.Body($"• {achievement}", theme, config);
            bullet.SpacingBefore = config.AchievementLineGap;
            elements.Add(bullet);
        }
    }

    private static void RenderSkills(
        CvSkillCategory category, CvTheme theme, CvLayoutConfig config, ICollection<WordElement> elements)
    {
        var names = string.Join(" · ", category.Skills.Select(skill => skill.Name));
        if (names.Length == 0)
            return;

        var line = string.IsNullOrWhiteSpace(category.Name) ? names : $"{category.Name}: {names}";
        elements.Add(Marked(line, theme, config));
    }

    private static void RenderLanguages(
        CvLanguage language, CvTheme theme, CvLayoutConfig config, ICollection<WordElement> elements)
    {
        if (string.IsNullOrWhiteSpace(language.Name))
            return;

        elements.Add(Marked($"{language.Name} ({language.Level})", theme, config));
    }

    private static void RenderInterests(
        string interest, CvTheme theme, CvLayoutConfig config, ICollection<WordElement> elements)
    {
        if (string.IsNullOrWhiteSpace(interest))
            return;

        elements.Add(Marked(interest, theme, config));
    }

    #endregion

    #region Lines

    /// <summary>An entry line, marked with the timeline dot.</summary>
    private static WordParagraph Marked(string text, CvTheme theme, CvLayoutConfig config)
        => CvText.Bold($"{Dot} {text}", theme, config);

    /// <summary>Two columns side by side, each holding its own elements.</summary>
    private static WordTable TwoColumnRow(
        IReadOnlyList<WordElement> left,
        IReadOnlyList<WordElement> right,
        CvLayoutConfig config,
        double leftFraction)
    {
        var usable = CvText.UsableWidth(config);

        var table = new WordTable();
        table.ColumnWidths(usable * leftFraction, usable * (1 - leftFraction));
        table.Borders(WordBorder.None);
        table.AddRow(new WordRow(new[] { Column(left), Column(right) }));

        return table;
    }

    /// <summary>A cell holding the given elements rather than a single text.</summary>
    private static WordCell Column(IReadOnlyList<WordElement> elements)
    {
        var cell = new WordCell(string.Empty);
        foreach (var element in elements)
            cell.Elements.Add(element);

        return cell;
    }

    #endregion
}