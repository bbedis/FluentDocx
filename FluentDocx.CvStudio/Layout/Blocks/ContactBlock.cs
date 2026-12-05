using FluentDocx.Model;
using FluentDocx.CvStudio.Theme;
using FluentDocx.CvStudio.Model;

namespace FluentDocx.CvStudio.Layout.Blocks;

/// <summary>
/// Renders a contact item with icon + value.
/// </summary>
internal static class ContactBlock
{
    /// <summary>
    /// Renders a single contact item.
    /// </summary>
    public static void Render(CvContactItem contact, CvTheme theme, CvLayoutConfig config, double width, ICollection<WordElement> elements)
    {
        var rowTable = new WordTable();
        rowTable.Borders(WordBorder.None);
        rowTable.ColumnWidths(config.IconSize + 4, width - config.IconSize - 4);

        var cellText = contact.Value;
        if (!string.IsNullOrEmpty(contact.Hyperlink))
        {
            // Try to add hyperlink if supported
            cellText = contact.Value;
        }

        var row = new WordRow(new[]
        {
            new WordCell("●") { ShadeColor = WordColor.FromHex(theme.PrimaryColorHex), Color = WordColor.White, Bold = true, FontSize = 8 },
            new WordCell(cellText) { FontSize = config.ContactFontSize, Color = WordColor.FromHex(theme.TextColorHex) }
        });
        rowTable.AddRow(row);
        elements.Add(rowTable);
    }
}
