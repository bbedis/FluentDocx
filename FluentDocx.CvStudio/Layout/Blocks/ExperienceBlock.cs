using FluentDocx.Model;
using FluentDocx.CvStudio.Theme;
using FluentDocx.CvStudio.Model;

namespace FluentDocx.CvStudio.Layout.Blocks;

/// <summary>
/// Renders an experience entry block with optional timeline marker.
/// </summary>
internal static class ExperienceBlock
{
    /// <summary>
    /// Renders a single experience entry.
    /// </summary>
    /// <param name="exp">Experience data.</param>
    /// <param name="theme">Current theme.</param>
    /// <param name="config">Layout config.</param>
    /// <param name="width">Column width in points.</param>
    /// <param name="elements">Collection to append elements to.</param>
    /// <param name="isFirst">Whether this is the first experience (controls section header rendering).</param>
    public static void Render(CvExperience exp, CvTheme theme, CvLayoutConfig config, double width, ICollection<WordElement> elements, bool isFirst = true)
    {
        if (isFirst)
        {
            SectionHeaderBlock.Render("💼", "EXPERIENCES", theme, config, width, elements);
        }

        // Timeline table (if enabled)
        if (config.ShowTimelineMarker)
        {
            RenderTimelineEntry(exp, theme, config, width, elements);
        }
        else
        {
            RenderPlainEntry(exp, theme, config, width, elements);
        }

        // Spacer between experience blocks
        elements.Add(SectionSpacing(config.AchievementLineGap + 2));
    }

    private static void RenderPlainEntry(CvExperience exp, CvTheme theme, CvLayoutConfig config, double width, ICollection<WordElement> elements)
    {
        // Company name (bold)
        if (!string.IsNullOrEmpty(exp.Company))
        {
            var para = new WordParagraph(exp.Company) { Bold = true, FontSize = config.ExperienceCompanySize ?? theme.BodySize, Color = WordColor.FromHex(theme.TextColorHex) };
            elements.Add(para);
        }

        // Date range (italic, muted, right-aligned)
        var dateStr = BuildDateRange(exp.StartDate, exp.EndDate);
        if (!string.IsNullOrEmpty(dateStr))
        {
            var para = new WordParagraph(dateStr) { Italic = true, FontSize = config.DateSize ?? theme.DateSize, Color = WordColor.FromHex(theme.MutedColorHex), Alignment = WordAlignment.Right };
            elements.Add(para);
        }

        // Role title (bold + italic)
        if (!string.IsNullOrEmpty(exp.Role))
        {
            var para = new WordParagraph(exp.Role) { Bold = true, Italic = true, FontSize = config.ExperienceRoleSize ?? theme.BodySize, Color = WordColor.FromHex(theme.TextColorHex) };
            elements.Add(para);
        }

        // Location (muted, small)
        if (!string.IsNullOrEmpty(exp.Location))
        {
            var para = new WordParagraph(exp.Location) { Italic = true, FontSize = config.DateSize ?? theme.DateSize, Color = WordColor.FromHex(theme.MutedColorHex) };
            elements.Add(para);
        }

        // Achievement bullets
        foreach (var achievement in exp.Achievements)
        {
            var para = new WordParagraph($"• {achievement}")
            {
                FontSize = config.BodySize ?? theme.BodySize,
                Color = WordColor.FromHex(theme.TextColorHex),
                SpacingBefore = config.AchievementLineGap
            };
            elements.Add(para);
        }
    }

    private static void RenderTimelineEntry(CvExperience exp, CvTheme theme, CvLayoutConfig config, double width, ICollection<WordElement> elements)
    {
        var bulletCount = exp.Achievements.Count;
        var totalRows = 3 + bulletCount; // company + date + role + bullets

        var timelineColWidth = 16;
        var contentColWidth = width - timelineColWidth - 4;

        var table = new WordTable();
        table.Borders(WordBorder.None);

        var cells = new List<WordCell>();
        // Timeline column: top dot
        cells.Add(new WordCell("●") { ShadeColor = WordColor.FromHex(theme.PrimaryColorHex), Color = WordColor.White, Bold = true, FontSize = 8 });

        // Content column: company
        var contentCell = new WordCell(string.Empty);
        var companyPara = !string.IsNullOrEmpty(exp.Company) ? new WordParagraph(exp.Company) { Bold = true, FontSize = config.ExperienceCompanySize ?? theme.BodySize, Color = WordColor.FromHex(theme.TextColorHex) } : null;
        var datePara = !string.IsNullOrEmpty(exp.StartDate) ? new WordParagraph(BuildDateRange(exp.StartDate, exp.EndDate)) { Italic = true, FontSize = config.DateSize ?? theme.DateSize, Color = WordColor.FromHex(theme.MutedColorHex), Alignment = WordAlignment.Right } : null;
        var rolePara = !string.IsNullOrEmpty(exp.Role) ? new WordParagraph(exp.Role) { Bold = true, Italic = true, FontSize = config.ExperienceRoleSize ?? theme.BodySize, Color = WordColor.FromHex(theme.TextColorHex) } : null;

        // Build multi-paragraph content cell
        var sb = new System.Text.StringBuilder();
        if (companyPara != null) sb.AppendLine(companyPara.Text);
        if (datePara != null) sb.AppendLine(datePara.Text);
        if (rolePara != null) sb.AppendLine(rolePara.Text);
        contentCell.Text = sb.ToString().TrimEnd();

        var row1 = new WordRow(new[] { cells[0], contentCell });
        table.AddRow(row1);

        // Middle rows: timeline line + bullets
        for (var i = 0; i < bulletCount; i++)
        {
            var timelineCell = new WordCell("") { CellBorder = WordBorder.Single, CellBorderColor = WordColor.FromHex(theme.SecondaryColorHex) };
            var bulletCell = new WordCell($"• {exp.Achievements[i]}")
            {
                FontSize = config.BodySize ?? theme.BodySize,
                Color = WordColor.FromHex(theme.TextColorHex),
            };
            table.AddRow(new WordRow(new[] { timelineCell, bulletCell }));
        }

        // Bottom row: timeline end dot
        var bottomRow = new WordRow(new[]
        {
            new WordCell("●") { ShadeColor = WordColor.FromHex(theme.PrimaryColorHex), Color = WordColor.White, Bold = true, FontSize = 8 },
            new WordCell("")
        });
        table.AddRow(bottomRow);

        table.ColumnWidths(timelineColWidth, contentColWidth);
        elements.Add(table);
    }

    private static string BuildDateRange(string startDate, string endDate)
    {
        if (string.IsNullOrEmpty(startDate)) return string.Empty;
        return string.IsNullOrEmpty(endDate) ? startDate : $"{startDate} – {endDate}";
    }

    private static WordParagraph SectionSpacing(double points) => new("")
    {
        SpacingBefore = points / 2,
        SpacingAfter = points / 2
    };
}
