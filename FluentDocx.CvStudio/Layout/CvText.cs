using FluentDocx.Model;
using FluentDocx.CvStudio.Theme;

namespace FluentDocx.CvStudio.Layout;

/// <summary>
/// The text and measurement helpers the CV layouts share.
/// </summary>
/// <remarks>
/// <para>
/// Every layout measures the same A4 page the same way and renders the same few kinds of
/// line. Those live here so a new layout does not carry a third copy of them.
/// </para>
/// <para>
/// <see cref="ReferenceTemplateLayout"/> does not use this — it predates it and renders its
/// own lines inline. It is left alone rather than rewritten beside new code.
/// </para>
/// </remarks>
internal static class CvText
{
    /// <summary>A4 width in points.</summary>
    public const double PageWidth = 595.0;

    /// <summary>The width a row can use between the page margins.</summary>
    public static double UsableWidth(CvLayoutConfig config)
        => PageWidth - config.PageLeftMargin - config.PageRightMargin;

    /// <summary>A line of body text.</summary>
    public static WordParagraph Body(string text, CvTheme theme, CvLayoutConfig config)
        => new(text)
        {
            FontSize = config.BodySize ?? theme.BodySize,
            FontName = theme.BodyFont,
            Color = WordColor.FromHex(theme.TextColorHex),
        };

    /// <summary>A bold line — an entry's title.</summary>
    public static WordParagraph Bold(string text, CvTheme theme, CvLayoutConfig config)
        => new(text)
        {
            Bold = true,
            FontSize = config.BodySize ?? theme.BodySize,
            FontName = theme.BodyFont,
            Color = WordColor.FromHex(theme.TextColorHex),
        };

    /// <summary>A muted line — a location, a date.</summary>
    public static WordParagraph Muted(string text, CvTheme theme, CvLayoutConfig config)
        => new(text)
        {
            Italic = true,
            FontSize = config.DateSize ?? theme.DateSize,
            Color = WordColor.FromHex(theme.MutedColorHex),
        };

    /// <summary>The candidate's name, at the heading size.</summary>
    public static WordParagraph Name(string text, CvTheme theme, CvLayoutConfig config)
        => new(text)
        {
            Bold = true,
            FontSize = config.NameSize ?? theme.HeadingSize,
            FontName = theme.HeadingFont,
            Color = WordColor.FromHex(theme.PrimaryColorHex),
        };

    /// <summary>A section header.</summary>
    public static WordParagraph Header(string label, CvTheme theme, CvLayoutConfig config)
        => new(label)
        {
            Bold = true,
            FontSize = config.SectionLabelSize ?? theme.SectionLabelSize,
            FontName = theme.HeadingFont,
            Color = WordColor.FromHex(theme.TextColorHex),
        };

    /// <summary>A date range, or the single date when there is no end.</summary>
    public static string DateRange(string start, string end)
    {
        if (string.IsNullOrWhiteSpace(start))
            return string.Empty;

        return string.IsNullOrWhiteSpace(end) ? start : $"{start} – {end}";
    }

    /// <summary>The first of the two that has text.</summary>
    public static string FirstText(string first, string second)
        => !string.IsNullOrWhiteSpace(first) ? first : second ?? string.Empty;
}