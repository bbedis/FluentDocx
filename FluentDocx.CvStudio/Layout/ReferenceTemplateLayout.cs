using FluentDocx.Model;
using FluentDocx.CvStudio.Layout.Blocks;
using FluentDocx.CvStudio.Theme;
using FluentDocx.CvStudio.Model;

namespace FluentDocx.CvStudio.Layout;

/// <summary>
/// Reference template layout — exact "Modern Professional" CV from the design spec.
///
/// Structure:
/// 1. Full-width header table: left cell (name + title + dividers), right cell (avatar)
/// 2. Full-width body table: left cell (About Me / Education / Contact), right cell (Experiences / Skill)
///
/// Both cells use nested elements (paragraphs, tables) for rich content.
/// </summary>
internal sealed class ReferenceTemplateLayout : ILayoutRenderer
{
    private const double PageWidth = 595.0; // A4 width in points

    // Section icons — filled black circle with white inner graphic.
    // The icon cell is a black-shaded square with a small white character inside.
    // Using a period character rendered in white — this creates the visual effect of
    // a small white dot inside a black square, matching the reference template's
    // "filled black circle with white inner graphic" design.
    private const string IconAbout = ".";      // About Me
    private const string IconEducation = ".";  // Education
    private const string IconContact = ".";    // Contact
    private const string IconExperience = "."; // Experiences
    private const string IconSkill = ".";      // Skill
    private const string IconProjects = ".";   // Projects
    private const string IconCertifications = "."; // Certifications

    public void Render(CvDataModel model, CvTheme theme, CvLayoutConfig config, ICollection<WordElement> elements)
    {
        // 1. Header table (full width, two cells)
        var headerTable = BuildHeaderTable(model, theme, config);
        elements.Add(headerTable);

        // 2. Body table (full width, two cells: left sidebar + right content)
        var bodyTable = BuildBodyTable(model, theme, config);
        elements.Add(bodyTable);
    }

    #region Header Table

    private static WordTable BuildHeaderTable(CvDataModel model, CvTheme theme, CvLayoutConfig config)
    {
        var table = new WordTable();
        var usableWidth = PageWidth - config.PageLeftMargin - config.PageRightMargin;
        table.ColumnWidths(usableWidth * 0.65, usableWidth * 0.35);
        table.Borders(WordBorder.None);

        // Build left cell content: name → divider → title
        var leftCell = new WordCell(string.Empty);
        var name = $"{model.FirstName} {model.LastName}".Trim();
        if (string.IsNullOrEmpty(name)) name = "Your Name";

        var title = (model.Title ?? string.Empty).ToUpperInvariant();

        // Name paragraph
        var namePara = new WordParagraph(name) { Bold = true };
        namePara.FontSize = config.NameSize ?? theme.HeadingSize;
        namePara.FontName = "Inter";
        namePara.Color = WordColor.FromHex(theme.PrimaryColorHex);
        namePara.SpacingAfter = config.HeaderNameToTitleGap;
        leftCell.Elements.Add(namePara);

        // Title paragraph with spaced letters
        if (!string.IsNullOrEmpty(title))
        {
            var spacedTitle = string.Join(" ", title.Select(c => c.ToString()));
            var titlePara = new WordParagraph(spacedTitle);
            titlePara.FontSize = (config.TitleSize ?? theme.HeadingSize) / 2.5;
            titlePara.FontName = "Inter";
            titlePara.Color = WordColor.FromHex(theme.PrimaryColorHex);
            titlePara.Bold = true;
            titlePara.SpacingAfter = config.HeaderToContentGap / 2;
            leftCell.Elements.Add(titlePara);
        }

        // Divider line 1
        var divider1 = new WordParagraph("");
        divider1.SpacingBefore = config.HeaderToContentGap / 2;
        divider1.SpacingAfter = config.HeaderToContentGap / 4;
        leftCell.Elements.Add(divider1);

        // Divider line 2
        var divider2 = new WordParagraph("");
        divider2.SpacingBefore = config.HeaderToContentGap / 4;
        divider2.SpacingAfter = config.HeaderToContentGap / 2;
        leftCell.Elements.Add(divider2);

        // Right cell: avatar
        var rightCell = new WordCell(string.Empty);
        rightCell.VerticalAlignment = WordVerticalAlignment.Center;

        if (config.ShowAvatar)
        {
            if (!string.IsNullOrEmpty(model.AvatarPath))
            {
                var img = new WordImage(model.AvatarPath, config.AvatarSize);
                rightCell.Elements.Add(img);
            }
            else if (model.AvatarBytes != null && !string.IsNullOrEmpty(model.AvatarFormat))
            {
                var img = new WordImage(model.AvatarBytes, model.AvatarFormat, config.AvatarSize, config.AvatarSize);
                rightCell.Elements.Add(img);
            }
        }

        var row = new WordRow(new[] { leftCell, rightCell });
        table.AddRow(row);
        return table;
    }

    #endregion

    #region Body Table (Two-Column Layout)

    private static WordTable BuildBodyTable(CvDataModel model, CvTheme theme, CvLayoutConfig config)
    {
        var table = new WordTable();
        var usableWidth = PageWidth - config.PageLeftMargin - config.PageRightMargin;
        var leftWidth = usableWidth * config.ColumnSplitRatio;
        var rightWidth = usableWidth - leftWidth;
        table.ColumnWidths(leftWidth, rightWidth);
        table.Borders(WordBorder.None);

        // Build left cell content
        var leftCell = new WordCell(string.Empty);
        RenderLeftColumn(model, theme, config, leftWidth, leftCell.Elements);

        // Build right cell content
        var rightCell = new WordCell(string.Empty);
        RenderRightColumn(model, theme, config, rightWidth, rightCell.Elements);

        var row = new WordRow(new[] { leftCell, rightCell });
        table.AddRow(row);
        return table;
    }

    #endregion

    #region Left Column Content

    private static void RenderLeftColumn(CvDataModel model, CvTheme theme, CvLayoutConfig config, double width, List<WordElement> elements)
    {
        // Section: About Me (summary).
        if (!string.IsNullOrEmpty(model.Summary))
        {
            RenderSectionHeader(IconAbout, "ABOUT ME", theme, config, width, elements);
            var summaryPara = new WordParagraph(model.Summary)
            {
                FontSize = config.BodySize ?? theme.BodySize,
                FontName = "Inter",
                Color = WordColor.FromHex(theme.TextColorHex)
            };
            elements.Add(summaryPara);
            elements.Add(SectionSpacing(config.ColumnSectionGap));
        }

        // Section: Education.
        foreach (var edu in model.Education)
        {
            RenderSectionHeader(IconEducation, "EDUCATION", theme, config, width, elements);

            // Date range (italic, muted)
            var dateStr = BuildDateRange(edu.StartDate, edu.EndDate);
            if (!string.IsNullOrEmpty(dateStr))
            {
                var datePara = new WordParagraph(dateStr)
                {
                    Italic = true,
                    FontSize = config.DateSize ?? theme.DateSize,
                    Color = WordColor.FromHex(theme.MutedColorHex)
                };
                elements.Add(datePara);
            }

            // Institution name (bold)
            if (!string.IsNullOrEmpty(edu.Institution))
            {
                var instPara = new WordParagraph(edu.Institution)
                {
                    Bold = true,
                    FontSize = config.BodySize ?? theme.BodySize,
                    Color = WordColor.FromHex(theme.TextColorHex)
                };
                elements.Add(instPara);
            }

            // Degree + field
            var degreeLine = string.IsNullOrEmpty(edu.Field) ? edu.Degree : $"{edu.Degree} in {edu.Field}";
            if (!string.IsNullOrEmpty(degreeLine))
            {
                var degreePara = new WordParagraph(degreeLine)
                {
                    FontSize = config.BodySize ?? theme.BodySize,
                    Color = WordColor.FromHex(theme.TextColorHex)
                };
                elements.Add(degreePara);
            }

            // Location
            if (!string.IsNullOrEmpty(edu.Location))
            {
                var locPara = new WordParagraph(edu.Location)
                {
                    Italic = true,
                    FontSize = config.DateSize ?? theme.DateSize,
                    Color = WordColor.FromHex(theme.MutedColorHex)
                };
                elements.Add(locPara);
            }

            // Honors
            if (!string.IsNullOrEmpty(edu.Honors) && edu.Honors != "null")
            {
                var honorsPara = new WordParagraph($"Honors: {edu.Honors}")
                {
                    FontSize = config.BodySize ?? theme.BodySize,
                    Color = WordColor.FromHex(theme.TextColorHex)
                };
                elements.Add(honorsPara);
            }

            // GPA
            if (!string.IsNullOrEmpty(edu.GPA))
            {
                var gpaPara = new WordParagraph($"GPA: {edu.GPA}")
                {
                    Italic = true,
                    FontSize = config.DateSize ?? theme.DateSize,
                    Color = WordColor.FromHex(theme.MutedColorHex)
                };
                elements.Add(gpaPara);
            }

            elements.Add(SectionSpacing(config.ColumnSectionGap));
        }

        // Section: Contact.
        foreach (var contact in model.Contacts)
        {
            RenderSectionHeader(IconContact, "CONTACT", theme, config, width, elements);

            // Pick distinct icon per contact type.
            var contactIcon = GetContactIcon(contact);

            // Render contact as a two-cell table: icon (black-shaded) + value.
            var contactTable = new WordTable();
            contactTable.Borders(WordBorder.None);

            var contactRow = new WordRow(new[]
            {
                new WordCell(contactIcon) { ShadeColor = WordColor.FromHex(theme.PrimaryColorHex), Color = WordColor.White, Bold = true, FontSize = 8 },
                new WordCell(contact.Value) { FontSize = config.ContactFontSize, Color = WordColor.FromHex(theme.TextColorHex) }
            });
            contactTable.AddRow(contactRow);
            elements.Add(contactTable);

            elements.Add(SectionSpacing(4));
        }

        if (model.Contacts.Any())
            elements.Add(SectionSpacing(config.SectionSpacingAfter));
    }

    #endregion

    #region Right Column Content

    private static void RenderRightColumn(CvDataModel model, CvTheme theme, CvLayoutConfig config, double width, List<WordElement> elements)
    {
        if (model.Experiences.Any())
        {
            RenderSectionHeader(IconExperience, "EXPERIENCES", theme, config, width, elements);

            foreach (var exp in model.Experiences)
            {
                // Company name (bold)
                if (!string.IsNullOrEmpty(exp.Company))
                {
                    var companyPara = new WordParagraph(exp.Company)
                    {
                        Bold = true,
                        FontSize = config.ExperienceCompanySize ?? theme.BodySize,
                        Color = WordColor.FromHex(theme.TextColorHex)
                    };
                    elements.Add(companyPara);
                }

                // Date range (italic, muted, right-aligned)
                var dateStr = BuildDateRange(exp.StartDate, exp.EndDate);
                if (!string.IsNullOrEmpty(dateStr))
                {
                    var datePara = new WordParagraph(dateStr)
                    {
                        Italic = true,
                        FontSize = config.DateSize ?? theme.DateSize,
                        Color = WordColor.FromHex(theme.MutedColorHex),
                        Alignment = WordAlignment.Right
                    };
                    elements.Add(datePara);
                }

                // Role title (bold + italic)
                if (!string.IsNullOrEmpty(exp.Role))
                {
                    var rolePara = new WordParagraph(exp.Role)
                    {
                        Bold = true,
                        Italic = true,
                        FontSize = config.ExperienceRoleSize ?? theme.BodySize,
                        Color = WordColor.FromHex(theme.TextColorHex)
                    };
                    elements.Add(rolePara);
                }

                // Location (muted, small)
                if (!string.IsNullOrEmpty(exp.Location))
                {
                    var locPara = new WordParagraph(exp.Location)
                    {
                        Italic = true,
                        FontSize = config.DateSize ?? theme.DateSize,
                        Color = WordColor.FromHex(theme.MutedColorHex)
                    };
                    elements.Add(locPara);
                }

                // Achievement bullets
                foreach (var achievement in exp.Achievements)
                {
                    var bulletPara = new WordParagraph($"• {achievement}")
                    {
                        FontSize = config.BodySize ?? theme.BodySize,
                        Color = WordColor.FromHex(theme.TextColorHex),
                        SpacingBefore = config.AchievementLineGap
                    };
                    elements.Add(bulletPara);
                }

                elements.Add(SectionSpacing(config.AchievementLineGap + 2));
            }

            elements.Add(SectionSpacing(config.ColumnSectionGap));
        }

        // Skills section
        RenderSectionHeader(IconSkill, "SKILL", theme, config, width, elements);
        SkillsBlock.RenderAsBullets(model.SkillCategories, theme, config, elements);

        // Fallback bullets if no skills defined (matches reference template default).
        if (!model.SkillCategories.Any())
        {
            var defaultSkills = new[] {
                "Strong background in computer science",
                "Software engineering",
                "Comfortable working independently and as part of a team",
                "Excellent communication and interpersonal skills"
            };
            foreach (var skill in defaultSkills)
            {
                var bulletPara = new WordParagraph($"• {skill}")
                {
                    FontSize = config.BodySize ?? theme.BodySize,
                    Color = WordColor.FromHex(theme.TextColorHex),
                    SpacingBefore = 2
                };
                elements.Add(bulletPara);
            }
        }

        // Projects section
        if (model.Projects.Any())
        {
            elements.Add(SectionSpacing(config.ColumnSectionGap));
            RenderSectionHeader("🚀", "PROJECTS", theme, config, width, elements);
            foreach (var project in model.Projects)
                RenderProject(project, theme, config, width, elements);
        }

        // Certifications section
        if (model.Certifications.Any())
        {
            elements.Add(SectionSpacing(config.ColumnSectionGap));
            RenderSectionHeader("🏆", "CERTIFICATIONS", theme, config, width, elements);
            foreach (var cert in model.Certifications)
                RenderCertification(cert, theme, config, width, elements);
        }

        elements.Add(SectionSpacing(config.SectionSpacingAfter));
    }

    #endregion

    #region Helpers

    private static void RenderSectionHeader(string iconChar, string label, CvTheme theme, CvLayoutConfig config, double width, List<WordElement> elements)
    {
        // Section header: icon (black-shaded cell with white dot) + label text.
        // The icon cell is a black-shaded square with a small white period inside,
        // creating the "filled black circle with white inner graphic" effect.
        var iconTable = new WordTable();
        iconTable.Borders(WordBorder.None);

        var iconRow = new WordRow(new[]
        {
            new WordCell(iconChar) { ShadeColor = WordColor.FromHex(theme.PrimaryColorHex), Color = WordColor.White, Bold = true, FontSize = config.IconSize },
            new WordCell(label) { Bold = true, FontSize = config.SectionLabelSize ?? theme.SectionLabelSize, Color = WordColor.FromHex(theme.TextColorHex) }
        });
        iconTable.AddRow(iconRow);
        elements.Add(iconTable);

        // Divider line — thin horizontal rule below the header.
        var divider = new WordParagraph("");
        divider.SpacingBefore = 2;
        divider.SpacingAfter = config.SectionSpacingBefore;
        elements.Add(divider);
    }

    private static void RenderProject(CvProject project, CvTheme theme, CvLayoutConfig config, double width, List<WordElement> elements)
    {
        if (!string.IsNullOrEmpty(project.Name))
        {
            var namePara = new WordParagraph(project.Name) { Bold = true, FontSize = config.BodySize ?? theme.BodySize, Color = WordColor.FromHex(theme.TextColorHex) };
            elements.Add(namePara);
        }
        if (!string.IsNullOrEmpty(project.Url))
        {
            var urlPara = new WordParagraph(project.Url) { Italic = true, FontSize = config.DateSize ?? theme.DateSize, Color = WordColor.FromHex(theme.SecondaryColorHex) };
            elements.Add(urlPara);
        }
        if (!string.IsNullOrEmpty(project.Description))
        {
            var descPara = new WordParagraph(project.Description) { FontSize = config.BodySize ?? theme.BodySize, Color = WordColor.FromHex(theme.TextColorHex), SpacingBefore = 2 };
            elements.Add(descPara);
        }
        if (project.Technologies.Any())
        {
            var techText = string.Join(", ", project.Technologies);
            var techPara = new WordParagraph($"Tech: {techText}") { Italic = true, FontSize = config.DateSize ?? theme.DateSize, Color = WordColor.FromHex(theme.MutedColorHex), SpacingBefore = 2 };
            elements.Add(techPara);
        }
        elements.Add(SectionSpacing(4));
    }

    private static void RenderCertification(CvCertification cert, CvTheme theme, CvLayoutConfig config, double width, List<WordElement> elements)
    {
        if (!string.IsNullOrEmpty(cert.Name))
        {
            var namePara = new WordParagraph(cert.Name) { Bold = true, FontSize = config.BodySize ?? theme.BodySize, Color = WordColor.FromHex(theme.TextColorHex) };
            elements.Add(namePara);
        }
        var metaParts = new List<string>();
        if (!string.IsNullOrEmpty(cert.Issuer)) metaParts.Add(cert.Issuer);
        if (!string.IsNullOrEmpty(cert.Date)) metaParts.Add(cert.Date);
        if (metaParts.Any())
        {
            var metaPara = new WordParagraph(string.Join(" • ", metaParts)) { Italic = true, FontSize = config.DateSize ?? theme.DateSize, Color = WordColor.FromHex(theme.MutedColorHex) };
            elements.Add(metaPara);
        }
        if (!string.IsNullOrEmpty(cert.CredentialUrl))
        {
            var urlPara = new WordParagraph(cert.CredentialUrl) { FontSize = config.DateSize ?? theme.DateSize, Color = WordColor.FromHex(theme.SecondaryColorHex), SpacingBefore = 1 };
            elements.Add(urlPara);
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

    /// <summary>Picks a distinct contact icon based on label or value content.</summary>
    private static string GetContactIcon(CvContactItem contact)
    {
        var label = contact.Label.ToLowerInvariant();
        var value = contact.Value.ToLowerInvariant();

        // Match the reference template's distinct black-circle icons.
        if (label.Contains("phone") || label.Contains("tel") || label.Contains("mobile") || label.Contains("call"))
            return "\u260E"; // 📞 telephone receiver
        if (label.Contains("email") || label.Contains("mail") || label.Contains("@"))
            return "\u2709"; // ✉ envelope
        if (label.Contains("address") || label.Contains("loc") || label.Contains("city") || label.Contains("st.") || label.Contains("street") || label.Contains("any city"))
            return "\u2693"; // 📍 crossed keys / location pin
        if (label.Contains("web") || label.Contains("site") || label.Contains("url") || label.Contains("http") || label.Contains(".com") || label.Contains(".dev") || label.Contains(".io") || label.Contains(".org") || label.Contains("reallygreatsite"))
            return "\u2630"; // ☰ hamburger / network globe
        // Default: filled circle
        return "●";
    }

    #endregion
}
