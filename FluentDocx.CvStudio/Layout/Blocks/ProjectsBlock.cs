using FluentDocx.Model;
using FluentDocx.CvStudio.Theme;
using FluentDocx.CvStudio.Model;

namespace FluentDocx.CvStudio.Layout.Blocks;

/// <summary>
/// Renders a project entry.
/// </summary>
internal static class ProjectsBlock
{
    /// <summary>
    /// Renders a single project entry.
    /// </summary>
    public static void Render(CvProject project, CvTheme theme, CvLayoutConfig config, double width, ICollection<WordElement> elements)
    {
        // Project name (bold)
        if (!string.IsNullOrEmpty(project.Name))
        {
            var namePara = new WordParagraph(project.Name) { Bold = true, FontSize = config.BodySize ?? theme.BodySize, Color = WordColor.FromHex(theme.TextColorHex) };
            elements.Add(namePara);
        }

        // URL
        if (!string.IsNullOrEmpty(project.Url))
        {
            var urlPara = new WordParagraph(project.Url) { Italic = true, FontSize = config.DateSize ?? theme.DateSize, Color = WordColor.FromHex(theme.SecondaryColorHex) };
            elements.Add(urlPara);
        }

        // Description
        if (!string.IsNullOrEmpty(project.Description))
        {
            var descPara = new WordParagraph(project.Description) { FontSize = config.BodySize ?? theme.BodySize, Color = WordColor.FromHex(theme.TextColorHex), SpacingBefore = 2 };
            elements.Add(descPara);
        }

        // Technologies
        if (project.Technologies.Any())
        {
            var techText = string.Join(", ", project.Technologies);
            var techPara = new WordParagraph($"Tech: {techText}") { Italic = true, FontSize = config.DateSize ?? theme.DateSize, Color = WordColor.FromHex(theme.MutedColorHex), SpacingBefore = 2 };
            elements.Add(techPara);
        }

        elements.Add(SectionSpacing(4));
    }

    private static WordParagraph SectionSpacing(double points) => new("")
    {
        SpacingBefore = points / 2,
        SpacingAfter = points / 2
    };
}
