using FluentDocx.Model;
using FluentDocx.CvStudio.Theme;
using FluentDocx.CvStudio.Model;

namespace FluentDocx.CvStudio.Layout.Blocks;

/// <summary>
/// Renders a summary/about me section.
/// </summary>
internal static class SummaryBlock
{
    /// <summary>
    /// Renders the summary paragraph.
    /// </summary>
    public static void Render(string summary, CvTheme theme, CvLayoutConfig config, double width, ICollection<WordElement> elements)
    {
        var para = new WordParagraph(summary)
        {
            FontSize = config.BodySize ?? theme.BodySize,
            FontName = "Inter",
            Color = WordColor.FromHex(theme.TextColorHex)
        };
        elements.Add(para);
    }
}
