using FluentDocx.Model;
using FluentDocx.CvStudio.Theme;
using FluentDocx.CvStudio.Model;

namespace FluentDocx.CvStudio.Layout.Blocks;

/// <summary>
/// Renders an education entry block.
/// </summary>
internal static class EducationBlock
{
    /// <summary>
    /// Renders a single education entry.
    /// </summary>
    public static void Render(CvEducation edu, CvTheme theme, CvLayoutConfig config, double width, ICollection<WordElement> elements)
    {
        // Date range (italic, muted)
        var dateStr = BuildDateRange(edu.StartDate, edu.EndDate);
        if (!string.IsNullOrEmpty(dateStr))
        {
            var para = new WordParagraph(dateStr) { Italic = true, FontSize = config.DateSize ?? theme.DateSize, Color = WordColor.FromHex(theme.MutedColorHex) };
            elements.Add(para);
        }

        // Institution name (bold)
        if (!string.IsNullOrEmpty(edu.Institution))
        {
            var para = new WordParagraph(edu.Institution) { Bold = true, FontSize = config.BodySize ?? theme.BodySize, Color = WordColor.FromHex(theme.TextColorHex) };
            elements.Add(para);
        }

        // Degree + field
        var degreeLine = string.IsNullOrEmpty(edu.Field) ? edu.Degree : $"{edu.Degree} in {edu.Field}";
        if (!string.IsNullOrEmpty(degreeLine))
        {
            var para = new WordParagraph(degreeLine) { FontSize = config.BodySize ?? theme.BodySize, Color = WordColor.FromHex(theme.TextColorHex) };
            elements.Add(para);
        }

        // Location
        if (!string.IsNullOrEmpty(edu.Location))
        {
            var para = new WordParagraph(edu.Location) { Italic = true, FontSize = config.DateSize ?? theme.DateSize, Color = WordColor.FromHex(theme.MutedColorHex) };
            elements.Add(para);
        }

        // Honors
        if (!string.IsNullOrEmpty(edu.Honors) && edu.Honors != "null")
        {
            var para = new WordParagraph($"Honors: {edu.Honors}") { FontSize = config.BodySize ?? theme.BodySize, Color = WordColor.FromHex(theme.TextColorHex) };
            elements.Add(para);
        }

        // GPA
        if (!string.IsNullOrEmpty(edu.GPA))
        {
            var para = new WordParagraph($"GPA: {edu.GPA}") { Italic = true, FontSize = config.DateSize ?? theme.DateSize, Color = WordColor.FromHex(theme.MutedColorHex) };
            elements.Add(para);
        }

        elements.Add(SectionSpacing(4));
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
