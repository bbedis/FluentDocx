using FluentDocx.Model;
using FluentDocx.CvStudio.Theme;

namespace FluentDocx.CvStudio.Indicators;

/// <summary>
/// Renders a skill proficiency indicator as a 5-dot rating using a table.
/// </summary>
/// <remarks>
/// Single-row, 6-column table: skill name (col1) + 5 dot cells (cols 2-6).
/// Each dot is a small shaded square (filled) or white square (empty).
/// </remarks>
internal static class ProficiencyDot
{
    /// <summary>
    /// Renders a dot rating for a single skill.
    /// </summary>
    /// <param name="skillName">Skill display name.</param>
    /// <param name="proficiency">Proficiency level 0–100.</param>
    /// <param name="theme">Current theme for color.</param>
    /// <param name="fontSize">Font size for the skill name (default 10pt).</param>
    /// <param name="dotSize">Dot cell size in points (default 8pt).</param>
    /// <returns>A <see cref="WordTable"/> representing the dot rating.</returns>
    public static WordTable Create(string skillName, int proficiency, CvTheme theme, double fontSize = 10, double dotSize = 8)
    {
        proficiency = Math.Clamp(proficiency, 0, 100);
        var filledDots = proficiency == 0 ? 0 : Math.Max(1, (int)Math.Round(proficiency / 20.0));

        var table = new WordTable();
        table.Borders(WordBorder.None);

        var cells = new List<WordCell>();
        cells.Add(new WordCell(skillName) { Bold = true, FontSize = fontSize, Color = WordColor.FromHex(theme.TextColorHex) });

        for (var i = 0; i < 5; i++)
        {
            var isFilled = i < filledDots;
            cells.Add(new WordCell("")
            {
                ShadeColor = isFilled ? WordColor.FromHex(theme.PrimaryColorHex) : WordColor.White,
            });
        }

        var row = new WordRow(cells);
        table.AddRow(row);

        // Col1 = name, cols 2-6 = dots
        var colWidths = new List<double> { skillName.Length * 6.5 + 10 };
        for (var i = 0; i < 5; i++) colWidths.Add(dotSize);
        table.ColumnWidths(colWidths.ToArray());

        return table;
    }
}
