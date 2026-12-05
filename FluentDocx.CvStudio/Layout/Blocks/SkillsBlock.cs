using FluentDocx.Model;
using FluentDocx.CvStudio.Theme;
using FluentDocx.CvStudio.Model;
using FluentDocx.CvStudio.Indicators;

namespace FluentDocx.CvStudio.Layout.Blocks;

/// <summary>
/// Renders a skills section with configurable indicator type.
/// </summary>
internal static class SkillsBlock
{
    /// <summary>
    /// Renders all skill categories.
    /// </summary>
    /// <param name="categories">Skill categories to render.</param>
    /// <param name="theme">Current theme.</param>
    /// <param name="config">Layout config.</param>
    /// <param name="width">Column width.</param>
    /// <param name="elements">Elements collection.</param>
    /// <param name="indicatorType">Visual indicator type (Bar, Dot, Pill, or None for plain bullets).</param>
    public static void Render(IEnumerable<CvSkillCategory> categories, CvTheme theme, CvLayoutConfig config, double width, ICollection<WordElement> elements, CvIndicatorType indicatorType = CvIndicatorType.Bar)
    {
        if (!categories.Any())
            return;

        foreach (var cat in categories)
        {
            if (!string.IsNullOrEmpty(cat.Name))
            {
                var catPara = new WordParagraph(cat.Name) { Bold = true, FontSize = config.BodySize ?? theme.BodySize, Color = WordColor.FromHex(theme.TextColorHex) };
                elements.Add(catPara);
            }

            foreach (var skill in cat.Skills)
            {
                var indicator = indicatorType switch
                {
                    CvIndicatorType.Bar => ProficiencyBar.Create(skill.Name, skill.Proficiency, theme, barWidth: width - 60, fontSize: config.BodySize ?? theme.BodySize),
                    CvIndicatorType.Dot => ProficiencyDot.Create(skill.Name, skill.Proficiency, theme, fontSize: config.BodySize ?? theme.BodySize),
                    CvIndicatorType.Pill => ProficiencyPill.Create(skill.Name, skill.Proficiency, theme, showValue: false, fontSize: (config.BodySize ?? theme.BodySize) - 1),
                    _ => null
                };

                if (indicator != null)
                    elements.Add(indicator);
                else
                    elements.Add(new WordParagraph($"• {skill.Name}") { FontSize = config.BodySize ?? theme.BodySize, Color = WordColor.FromHex(theme.TextColorHex) });
            }

            elements.Add(SectionSpacing(4));
        }
    }

    /// <summary>
    /// Renders skills as plain bullet list (no proficiency indicators).
    /// Used by the reference template which shows skills as bullet text.
    /// </summary>
    public static void RenderAsBullets(IEnumerable<CvSkillCategory> categories, CvTheme theme, CvLayoutConfig config, ICollection<WordElement> elements)
    {
        if (!categories.Any())
            return;

        foreach (var cat in categories)
        {
            foreach (var skill in cat.Skills)
            {
                var para = new WordParagraph($"• {skill.Name}")
                {
                    FontSize = config.BodySize ?? theme.BodySize,
                    Color = WordColor.FromHex(theme.TextColorHex),
                    SpacingBefore = 2
                };
                elements.Add(para);
            }
        }
    }

    private static WordParagraph SectionSpacing(double points) => new("")
    {
        SpacingBefore = points / 2,
        SpacingAfter = points / 2
    };
}
