using FluentDocx.Model;
using FluentDocx.CvStudio.Theme;
using FluentDocx.CvStudio.Model;

namespace FluentDocx.CvStudio.Layout.Blocks;

/// <summary>
/// Renders a certification entry.
/// </summary>
internal static class CertificationsBlock
{
    /// <summary>
    /// Renders a single certification entry.
    /// </summary>
    public static void Render(CvCertification cert, CvTheme theme, CvLayoutConfig config, double width, ICollection<WordElement> elements)
    {
        // Certification name (bold)
        if (!string.IsNullOrEmpty(cert.Name))
        {
            var namePara = new WordParagraph(cert.Name) { Bold = true, FontSize = config.BodySize ?? theme.BodySize, Color = WordColor.FromHex(theme.TextColorHex) };
            elements.Add(namePara);
        }

        // Issuer + Date
        var metaParts = new List<string>();
        if (!string.IsNullOrEmpty(cert.Issuer)) metaParts.Add(cert.Issuer);
        if (!string.IsNullOrEmpty(cert.Date)) metaParts.Add(cert.Date);

        if (metaParts.Any())
        {
            var metaPara = new WordParagraph(string.Join(" • ", metaParts)) { Italic = true, FontSize = config.DateSize ?? theme.DateSize, Color = WordColor.FromHex(theme.MutedColorHex) };
            elements.Add(metaPara);
        }

        // Credential URL
        if (!string.IsNullOrEmpty(cert.CredentialUrl))
        {
            var urlPara = new WordParagraph(cert.CredentialUrl) { FontSize = config.DateSize ?? theme.DateSize, Color = WordColor.FromHex(theme.SecondaryColorHex), SpacingBefore = 1 };
            elements.Add(urlPara);
        }

        elements.Add(SectionSpacing(4));
    }

    private static WordParagraph SectionSpacing(double points) => new("")
    {
        SpacingBefore = points / 2,
        SpacingAfter = points / 2
    };
}
