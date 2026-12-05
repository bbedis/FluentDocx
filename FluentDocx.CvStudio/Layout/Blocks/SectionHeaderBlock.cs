using FluentDocx.Model;
using FluentDocx.CvStudio.Theme;
using FluentDocx.CvStudio.Model;

namespace FluentDocx.CvStudio.Layout.Blocks;

/// <summary>
/// Renders a section icon row: filled black circle + section label.
/// </summary>
internal static class SectionHeaderBlock
{
    /// <summary>
    /// Renders a section icon row: filled circle + label, then a divider line.
    /// </summary>
    /// <param name="iconChar">Unicode character for the icon (rendered as white text on shaded background).</param>
    /// <param name="label">Section label text (e.g. "EXPERIENCES").</param>
    /// <param name="theme">Current theme.</param>
    /// <param name="config">Layout config.</param>
    /// <param name="width">Total width of the section in points.</param>
    /// <param name="elements">Collection to append elements to.</param>
    public static void Render(string iconChar, string label, CvTheme theme, CvLayoutConfig config, double width, ICollection<WordElement> elements)
    {
        var iconTable = new WordTable();
        iconTable.ColumnWidths(config.IconSize + 4, width - config.IconSize - 4);
        iconTable.Borders(WordBorder.None);

        var iconRow = new WordRow(new[]
        {
            new WordCell(iconChar) { ShadeColor = WordColor.FromHex(theme.PrimaryColorHex), Color = WordColor.White, Bold = true, FontSize = config.IconSize },
            new WordCell(label) { Bold = true, FontSize = config.SectionLabelSize ?? theme.SectionLabelSize, Color = WordColor.FromHex(theme.TextColorHex) }
        });
        iconTable.AddRow(iconRow);
        elements.Add(iconTable);

        // Divider line
        var divider = new WordParagraph("");
        divider.SpacingBefore = 2;
        divider.SpacingAfter = config.SectionSpacingBefore;
        elements.Add(divider);
    }
}
