using FluentDocx.Model;
using FluentDocx.CvStudio.Model;
using FluentDocx.CvStudio.Theme;

namespace FluentDocx.CvStudio.Layout;

/// <summary>
/// A CV reproducing the supplied template: a centred name whose first name is tracked, one
/// table carrying the profile, contact and formation blocks, and the rest in flow.
/// </summary>
/// <remarks>
/// <para>
/// Built against the file rather than against a description of it. Two things about it are
/// easy to get wrong and are worth stating: its dividers are per-<em>cell</em> borders — a
/// rule on one side of a cell — not paragraph borders, and its name is one paragraph carrying
/// two runs, a tracked bold first name beside a plain last name.
/// </para>
/// <para>
/// Two things in the file are not reachable and are not faked. The five anchored groups that
/// draw its vertical rules are absolutely-positioned shapes (§D2.4), and the tab stops that
/// hold its skills and interests columns apart have no counterpart in a flow model. Both are
/// recorded in §D2.6 rather than approximated silently.
/// </para>
/// </remarks>
internal sealed class SectionedTemplateLayout : ILayoutRenderer
{
    /// <summary>
    /// The template's two columns as fractions of the usable width — 6454 and 3081 twips of
    /// a 9535-twip table. A fraction rather than the twips themselves, so the columns keep
    /// their proportion when the margins change.
    /// </summary>
    private const double LeftColumnFraction = 6454.0 / 9535.0;

    /// <summary>The rule the template draws between its blocks.</summary>
    private const WordBorder Rule = WordBorder.Single;

    /// <inheritdoc />
    public void Render(CvDataModel model, CvTheme theme, CvLayoutConfig config, ICollection<WordElement> elements)
    {
        elements.Add(Name(model, theme, config));

        if (BlockTable(model, theme, config) is { } block)
            elements.Add(block);

        AppendExperience(model, theme, config, elements);
        AppendFooter(model, theme, config, elements);
    }

    #region Name

    /// <summary>
    /// The name, centred: its first name tracked and bold, its last name plain.
    /// </summary>
    /// <remarks>
    /// The template stores the tracking as space-separated letters in one run and leaves the
    /// last name untracked in a second — two runs, one paragraph, which is why
    /// <see cref="WordParagraph.FromRuns"/> exists.
    /// </remarks>
    private static WordParagraph Name(CvDataModel model, CvTheme theme, CvLayoutConfig config)
    {
        var size = config.NameSize ?? theme.HeadingSize;
        var font = theme.HeadingFont;

        var first = Track(Upper(model.FirstName));
        var last = Upper(model.LastName);

        if (first.Length == 0 && last.Length == 0)
        {
            first = Track("Your Name");
            last = string.Empty;
        }

        // The template's tracked run carries a trailing space before the plain one.
        var tracked = last.Length > 0 ? first + " " : first;

        var paragraph = WordParagraph.FromRuns(run =>
        {
            run.Bold().FontSize(size).FontName(font).Text(tracked);

            if (last.Length > 0)
                run.FontSize(size).FontName(font).Text(last);
        });

        paragraph.Alignment = WordAlignment.Center;
        return paragraph;
    }

    /// <summary>Tracks a name by storing its letters space-separated in a single run.</summary>
    private static string Track(string text)
        => string.Join(" ", Upper(text).Select(character => character.ToString()));

    private static string Upper(string text)
        => (text ?? string.Empty).ToUpperInvariant();

    #endregion

    #region The one table

    /// <summary>
    /// The table the template builds its block from: the two column labels, the summary beside
    /// the contact details, then the formation entries — the last of them spanning both
    /// columns.
    /// </summary>
    private static WordTable? BlockTable(CvDataModel model, CvTheme theme, CvLayoutConfig config)
    {
        var usable = CvText.UsableWidth(config);

        var table = new WordTable();
        table.ColumnWidths(usable * LeftColumnFraction, usable * (1 - LeftColumnFraction));

        table.AddRow(new WordRow(
        [
            LabelCell(model.Labels.Profile, WordBorderSide.Top, theme, config),
            LabelCell(model.Labels.Contact, WordBorderSide.Top, theme, config),
        ]));

        table.AddRow(new WordRow(
        [
            SummaryCell(model.Summary, theme, config, WordBorderSide.Bottom),
            ContactCell(model, theme, config, WordBorderSide.Bottom),
        ]));

        for (var index = 0; index < model.Education.Count; index++)
        {
            table.AddRow(EducationRow(
                model.Education[index],
                model.Labels.Education,
                isFirst: index == 0,
                isLast: index == model.Education.Count - 1,
                theme,
                config));
        }

        return table.Rows.Count == 0 ? null : table;
    }

    /// <summary>
    /// One formation entry. The header rides with the first entry only — once per section, not
    /// once per entry — and the last entry spans both columns.
    /// </summary>
    private static WordRow EducationRow(
        CvEducation education,
        string? header,
        bool isFirst,
        bool isLast,
        CvTheme theme,
        CvLayoutConfig config)
    {
        var date = CvText.DateRange(education.StartDate, education.EndDate);

        var entry = new List<WordElement>();
        if (isFirst && !string.IsNullOrWhiteSpace(header))
            entry.Add(CvText.Header(header, theme, config));

        // The template leads an entry with its institution in bold, then follows it with the
        // degree — "ÉCOLE AMÉDÉ AUTRAN - MASTER EN INGÉNIERIE AÉROSPATIALE".
        if (!string.IsNullOrWhiteSpace(education.Institution))
            entry.Add(CvText.Bold(education.Institution, theme, config));

        if (!string.IsNullOrWhiteSpace(education.Degree))
        {
            var degree = string.IsNullOrWhiteSpace(education.Field)
                ? education.Degree
                : $"{education.Degree} — {education.Field}";
            entry.Add(CvText.Body($"- {degree}", theme, config));
        }

        if (isLast)
        {
            // The template puts the last entry's date inline rather than in a cell of its own.
            if (date.Length > 0)
                entry.Add(CvText.Muted(date, theme, config));

            var spanning = new WordCell(string.Empty) { ColSpan = 2 };
            foreach (var element in entry)
                spanning.Elements.Add(element);

            RuleOn(spanning, WordBorderSide.Bottom);
            return new WordRow([spanning]);
        }

        // Only the first formation row is ruled above; the rows between are not.
        var rule = isFirst ? WordBorderSide.Top : WordBorderSide.None;

        var left = new WordCell(string.Empty);
        foreach (var element in entry)
            left.Elements.Add(element);
        RuleOn(left, rule);

        var right = new WordCell(string.Empty);
        var dateParagraph = CvText.Muted(date, theme, config);
        dateParagraph.Alignment = WordAlignment.Right;
        right.Elements.Add(dateParagraph);
        RuleOn(right, rule);

        return new WordRow([left, right]);
    }

    /// <summary>A cell carrying the profile's label, ruled above.</summary>
    private static WordCell LabelCell(string? label, WordBorderSide rule, CvTheme theme, CvLayoutConfig config)
    {
        var cell = new WordCell(string.Empty);

        if (!string.IsNullOrWhiteSpace(label))
            cell.Elements.Add(CvText.Header(label, theme, config));

        RuleOn(cell, rule);
        return cell;
    }

    /// <summary>A cell carrying the summary, ruled below.</summary>
    private static WordCell SummaryCell(string summary, CvTheme theme, CvLayoutConfig config, WordBorderSide rule)
    {
        var cell = new WordCell(string.Empty);

        if (!string.IsNullOrWhiteSpace(summary))
            cell.Elements.Add(CvText.Body(summary, theme, config));

        RuleOn(cell, rule);
        return cell;
    }

    /// <summary>A cell carrying the contact details, ruled below.</summary>
    private static WordCell ContactCell(CvDataModel model, CvTheme theme, CvLayoutConfig config, WordBorderSide rule)
    {
        var cell = new WordCell(string.Empty);

        foreach (var item in model.Contacts)
        {
            if (string.IsNullOrWhiteSpace(item.Value))
                continue;

            var line = string.IsNullOrWhiteSpace(item.Label)
                ? item.Value
                : $"{item.Label}: {item.Value}";

            cell.Elements.Add(CvText.Body(line, theme, config));
        }

        RuleOn(cell, rule);
        return cell;
    }

    /// <summary>
    /// Draws the rule on one side of a cell. A side the template did not rule is left alone —
    /// an absent side inherits from the table style, which is a different answer.
    /// </summary>
    private static void RuleOn(WordCell cell, WordBorderSide side)
    {
        if (side != WordBorderSide.None)
            cell.Borders(side, Rule);
    }

    #endregion

    #region What follows the table

    /// <summary>
    /// The experience section. The template leads an entry with its company in bold, follows it
    /// with the role, and right-aligns the date against a tab stop. A flow model has no tab
    /// stop, so the entry line is a two-column table — the same result, reached a different way.
    /// </summary>
    private static void AppendExperience(
        CvDataModel model, CvTheme theme, CvLayoutConfig config, ICollection<WordElement> elements)
    {
        if (model.Experiences.Count == 0)
            return;

        if (!string.IsNullOrWhiteSpace(model.Labels.Experience))
            elements.Add(CvText.Header(model.Labels.Experience, theme, config));

        foreach (var experience in model.Experiences)
        {
            var date = CvText.DateRange(experience.StartDate, experience.EndDate);
            var title = EntryTitle(experience);

            if (title.Length > 0 || date.Length > 0)
                elements.Add(EntryLine(title, date, theme, config));

            if (!string.IsNullOrWhiteSpace(experience.Location))
                elements.Add(CvText.Muted(experience.Location, theme, config));

            foreach (var achievement in experience.Achievements)
            {
                if (string.IsNullOrWhiteSpace(achievement))
                    continue;

                var bullet = CvText.Body(achievement, theme, config);
                bullet.SpacingBefore = config.AchievementLineGap;
                elements.Add(bullet);
            }
        }
    }

    /// <summary>An entry's line: its title on the left, its date right-aligned beside it.</summary>
    private static WordTable EntryLine(string title, string date, CvTheme theme, CvLayoutConfig config)
    {
        var usable = CvText.UsableWidth(config);

        var titleCell = new WordCell(string.Empty);
        titleCell.Elements.Add(CvText.Bold(title, theme, config));

        var dateCell = new WordCell(string.Empty);
        var dateParagraph = CvText.Muted(date, theme, config);
        dateParagraph.Alignment = WordAlignment.Right;
        dateCell.Elements.Add(dateParagraph);

        var table = new WordTable();
        table.ColumnWidths(usable * 0.72, usable * 0.28);
        table.AddRow(new WordRow([titleCell, dateCell]));

        return table;
    }

    /// <summary>
    /// An entry's title: the company in bold, followed by the role — as the template writes it.
    /// </summary>
    private static string EntryTitle(CvExperience experience)
    {
        if (string.IsNullOrWhiteSpace(experience.Company))
            return experience.Role ?? string.Empty;

        if (string.IsNullOrWhiteSpace(experience.Role))
            return experience.Company;

        return $"{experience.Company} - {experience.Role}";
    }

    /// <summary>
    /// The skills, languages and interests that follow. The template holds the last two side by
    /// side in one paragraph separated by tabs; a flow model has no tab stop, so they are two
    /// columns of a table instead.
    /// </summary>
    private static void AppendFooter(
        CvDataModel model, CvTheme theme, CvLayoutConfig config, ICollection<WordElement> elements)
    {
        var left = new List<WordElement>();

        // The template heads skills and languages with one label — "COMPÉTENCES & LANGUES".
        if (!string.IsNullOrWhiteSpace(model.Labels.SkillsAndLanguages))
            left.Add(CvText.Header(model.Labels.SkillsAndLanguages, theme, config));

        foreach (var category in model.SkillCategories)
        {
            var names = string.Join(" · ", category.Skills.Select(skill => skill.Name));
            if (names.Length == 0)
                continue;

            left.Add(CvText.Body(
                string.IsNullOrWhiteSpace(category.Name) ? names : $"{category.Name}: {names}",
                theme, config));
        }

        foreach (var language in model.Languages)
        {
            if (!string.IsNullOrWhiteSpace(language.Name))
                left.Add(CvText.Body($"{language.Name} ({language.Level})", theme, config));
        }

        var right = new List<WordElement>();

        if (!string.IsNullOrWhiteSpace(model.Labels.Interests))
            right.Add(CvText.Header(model.Labels.Interests, theme, config));

        foreach (var interest in model.Interests)
        {
            if (!string.IsNullOrWhiteSpace(interest))
                right.Add(CvText.Body(interest, theme, config));
        }

        if (left.Count == 0 && right.Count == 0)
            return;

        var usable = CvText.UsableWidth(config);

        var leftCell = new WordCell(string.Empty);
        foreach (var element in left)
            leftCell.Elements.Add(element);

        var rightCell = new WordCell(string.Empty);
        foreach (var element in right)
            rightCell.Elements.Add(element);

        var table = new WordTable();
        table.ColumnWidths(usable * 0.5, usable * 0.5);
        table.AddRow(new WordRow([leftCell, rightCell]));

        elements.Add(table);
    }

    #endregion
}