using FluentDocx.Model;
using FluentDocx.CvStudio.Theme;

namespace FluentDocx.CvStudio.Indicators;

/// <summary>
/// Renders a skill proficiency indicator as a colored pill/tag using a table.
/// </summary>
/// <remarks>
/// Single-cell table with shaded background (Primary color) and white text.
/// Text includes skill name and optionally proficiency percentage.
/// </remarks>
internal static class ProficiencyPill
{
    /// <summary>
    /// Renders a pill indicator for a single skill.
    /// </summary>
    /// <param name="skillName">Skill display name.</param>
    /// <param name="proficiency">Proficiency level 0–100.</param>
    /// <param name="theme">Current theme for color.</param>
    /// <param name="showValue">Whether to show the proficiency percentage.</param>
    /// <param name="fontSize">Font size for the pill text (default 9pt).</param>
    /// <returns>A <see cref="WordTable"/> representing the pill.</returns>
    public static WordTable Create(string skillName, int proficiency, CvTheme theme, bool showValue = false, double fontSize = 9)
    {
        proficiency = Math.Clamp(proficiency, 0, 100);

        var text = showValue ? $"{skillName} ({proficiency}%)" : skillName;

        var table = new WordTable();
        table.Borders(WordBorder.None);

        var cell = new WordCell(text)
        {
            ShadeColor = WordColor.FromHex(theme.PrimaryColorHex),
            Color = WordColor.White,
            Bold = true,
            FontSize = fontSize,
        };

        var row = new WordRow(new[] { cell });
        table.AddRow(row);

        // Auto-width based on text length
        var width = Math.Max(text.Length * 7 + 20, 60);
        table.ColumnWidths(width);

        return table;
    }
}
