using FluentDocx.Model;
using FluentDocx.CvStudio.Theme;
using FluentDocx.CvStudio.Model;
using FluentDocx.CvStudio.Indicators;

namespace FluentDocx.CvStudio.Layout.Blocks;

/// <summary>
/// Renders a language entry with optional proficiency indicator.
/// </summary>
internal static class LanguageBlock
{
    /// <summary>
    /// Renders a single language entry.
    /// </summary>
    /// <param name="language">Language data.</param>
    /// <param name="theme">Current theme.</param>
    /// <param name="config">Layout config.</param>
    /// <param name="width">Column width.</param>
    /// <param name="elements">Elements collection.</param>
    /// <param name="indicatorType">Indicator type for proficiency (Bar, Dot, Pill, or null for plain text).</param>
    public static void Render(CvLanguage language, CvTheme theme, CvLayoutConfig config, double width, ICollection<WordElement> elements, CvIndicatorType? indicatorType = null)
    {
        if (indicatorType == null)
        {
            // Plain text: "Language — Level"
            var text = $"{language.Name} — {language.Level}";
            var para = new WordParagraph(text)
            {
                FontSize = config.BodySize ?? theme.BodySize,
                Color = WordColor.FromHex(theme.TextColorHex)
            };
            elements.Add(para);
        }
        else
        {
            // Convert proficiency level to numeric for indicators
            var numericLevel = language.Level switch
            {
                CvProficiencyLevel.Beginner => 20,
                CvProficiencyLevel.Intermediate => 40,
                CvProficiencyLevel.Advanced => 60,
                CvProficiencyLevel.Fluent => 80,
                CvProficiencyLevel.Native => 100,
                _ => 50
            };

            var indicator = indicatorType.Value switch
            {
                CvIndicatorType.Bar => ProficiencyBar.Create(language.Name, numericLevel, theme, barWidth: width - 60, fontSize: config.BodySize ?? theme.BodySize),
                CvIndicatorType.Dot => ProficiencyDot.Create(language.Name, numericLevel, theme, fontSize: config.BodySize ?? theme.BodySize),
                CvIndicatorType.Pill => ProficiencyPill.Create(language.Name, numericLevel, theme, showValue: false, fontSize: (config.BodySize ?? theme.BodySize) - 1),
                _ => null
            };

            if (indicator != null)
                elements.Add(indicator);
            else
                elements.Add(new WordParagraph(language.Name) { FontSize = config.BodySize ?? theme.BodySize, Color = WordColor.FromHex(theme.TextColorHex) });
        }

        elements.Add(SectionSpacing(4));
    }

    private static WordParagraph SectionSpacing(double points) => new("")
    {
        SpacingBefore = points / 2,
        SpacingAfter = points / 2
    };
}
