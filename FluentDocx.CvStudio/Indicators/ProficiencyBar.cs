using FluentDocx.Model;
using FluentDocx.CvStudio.Theme;

namespace FluentDocx.CvStudio.Indicators;

/// <summary>
/// Renders a skill proficiency indicator as a proportional fill bar using a table.
/// </summary>
/// <remarks>
/// Two-row, two-column table:
/// Row 1: skill name (left) + empty bar background (right).
/// Row 2: empty + filled bar (colored cell with width proportional to proficiency).
/// </remarks>
internal static class ProficiencyBar
{
    /// <summary>
    /// Renders a proficiency bar for a single skill.
    /// </summary>
    /// <param name="skillName">Skill display name.</param>
    /// <param name="proficiency">Proficiency level 0–100.</param>
    /// <param name="theme">Current theme for color.</param>
    /// <param name="barWidth">Total bar width in points (default 120).</param>
    /// <param name="fontSize">Font size for the skill name (default 10pt).</param>
    /// <returns>A <see cref="WordTable"/> representing the proficiency bar.</returns>
    public static WordTable Create(string skillName, int proficiency, CvTheme theme, double barWidth = 120, double fontSize = 10)
    {
        proficiency = Math.Clamp(proficiency, 0, 100);

        var table = new WordTable();
        table.Borders(WordBorder.None);

        // Calculate column widths: col1 = skill name label, col2 = bar
        var nameLabelWidth = Math.Min(skillName.Length * 6.5 + 10, barWidth * 0.45);
        var barWidthPts = barWidth - nameLabelWidth;

        var fillWidth = barWidthPts * (proficiency / 100.0);
        var emptyWidth = barWidthPts - fillWidth;

        // Row 1: label + bar background
        var row1 = new WordRow(new[]
        {
            new WordCell(skillName) { Bold = true, FontSize = fontSize, Color = WordColor.FromHex(theme.TextColorHex) },
            new WordCell("") { ShadeColor = WordColor.FromHex(theme.SecondaryColorHex) }
        });
        table.AddRow(row1);

        // Row 2: empty cell + filled bar
        var row2 = new WordRow(new[]
        {
            new WordCell(""),
            new WordCell("") { ShadeColor = proficiency > 0 ? WordColor.FromHex(theme.PrimaryColorHex) : null }
        });
        table.AddRow(row2);

        table.ColumnWidths(nameLabelWidth, barWidthPts);

        return table;
    }
}
