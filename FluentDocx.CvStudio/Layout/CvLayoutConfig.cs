namespace FluentDocx.CvStudio.Layout;

/// <summary>Spacing density for a CV layout.</summary>
public enum CvSpacing { Compact, Standard, Spacious }

/// <summary>Avatar fit mode for portrait rendering.</summary>
public enum CvAvatarFit { Cover, Contain, Fill }

/// <summary>Configuration object controlling every geometric and typographic detail of a CV layout.</summary>
/// <remarks>
/// Holds the reference template exact values so the builder can override them per-call.
/// </remarks>
public sealed class CvLayoutConfig
{
    /// <summary>The layout preset being configured.</summary>
    public CvLayoutPreset Preset { get; set; } = CvLayoutPreset.ReferenceTemplate;

    #region Page geometry (in points)

    /// <summary>Top margin in pt. Default: 36pt (~12.7mm).</summary>
    public double PageTopMargin { get; set; } = 36;

    /// <summary>Bottom margin in pt.</summary>
    public double PageBottomMargin { get; set; } = 36;

    /// <summary>Left margin in pt. Default: 28pt.</summary>
    public double PageLeftMargin { get; set; } = 28;

    /// <summary>Right margin in pt.</summary>
    public double PageRightMargin { get; set; } = 28;

    /// <summary>Left column fraction of total usable width. Default: 0.35 (35%).</summary>
    public double ColumnSplitRatio { get; set; } = 0.35;

    #endregion

    #region Typography overrides (null = use theme defaults)

    /// <summary>Explicit pt for the name text. Null uses theme.</summary>
    public double? NameSize { get; set; }

    /// <summary>Explicit pt for title text. Null uses theme heading size.</summary>
    public double? TitleSize { get; set; }

    /// <summary>Explicit letter-tracking pt for title text. Default: 4pt.</summary>
    public int TitleLetterSpacing { get; set; } = 4;

    /// <summary>Title font override. Null uses theme heading font.</summary>
    public string? TitleFont { get; set; }

    /// <summary>Explicit pt for body text. Null uses theme body size.</summary>
    public double? BodySize { get; set; }

    /// <summary>Explicit pt for section label text. Null uses theme section label size.</summary>
    public double? SectionLabelSize { get; set; }

    /// <summary>Explicit pt for date strings. Null uses theme date size.</summary>
    public double? DateSize { get; set; }

    #endregion

    #region Avatar settings

    /// <summary>Whether to render the avatar photo. Default: true.</summary>
    public bool ShowAvatar { get; set; } = true;

    /// <summary>Avatar shape in points (width = height, square aspect). Default: 68pt.</summary>
    public double AvatarSize { get; set; } = 68;

    /// <summary>Avatar fill/clip mode. Default: Cover.</summary>
    public CvAvatarFit AvatarFit { get; set; } = CvAvatarFit.Cover;

    #endregion

    #region Divider / rule settings

    /// <summary>Horizontal divider line thickness in pt. Default: 0.75pt (thin black).</summary>
    public double DividerThickness { get; set; } = 0.75;

    /// <summary>Divider color hex. Default: "000000" (black).</summary>
    public string DividerColorHex { get; set; } = "000000";

    #endregion

    #region Section icon settings

    /// <summary>Icon cell size in pt. Default: 12pt × 12pt.</summary>
    public double IconSize { get; set; } = 12;

    /// <summary>Whether to render filled-circle section icons. Default: true.</summary>
    public bool ShowSectionIcons { get; set; } = true;

    #endregion

    #region Spacing controls (in pt)

    /// <summary>Gap between name row and title row inside header. Default: 2pt.</summary>
    public double HeaderNameToTitleGap { get; set; } = 2;

    /// <summary>Vertical gap between header area and column area. Default: 10pt.</summary>
    public double HeaderToContentGap { get; set; } = 10;

    /// <summary>Default spacing before a section icon row. Default: 6pt.</summary>
    public double SectionSpacingBefore { get; set; } = 6;

    /// <summary>Default spacing after a section block body. Default: 8pt.</summary>
    public double SectionSpacingAfter { get; set; } = 8;

    /// <summary>Default spacing between two column sections vertically. Default: 16pt.</summary>
    public double ColumnSectionGap { get; set; } = 16;

    #endregion

    #region Contact settings

    /// <summary>Separator between contact items on the same line. Default: " · ".</summary>
    public string ContactSeparator { get; set; } = " · ";

    /// <summary>Font pt for contact text. Default: 10pt.</summary>
    public double ContactFontSize { get; set; } = 10;

    #endregion

    #region Experience settings

    /// <summary>Whether to show the vertical timeline marker next to each experience block. Default: false (not in reference template).</summary>
    public bool ShowTimelineMarker { get; set; } = false;

    /// <summary>Font pt for company name. Null uses theme body size.</summary>
    public double? ExperienceCompanySize { get; set; }

    /// <summary>Font pt for role/title text. Null uses theme body size.</summary>
    public double? ExperienceRoleSize { get; set; }

    /// <summary>Default spacing between achievement bullet lines. Default: 2pt.</summary>
    public double AchievementLineGap { get; set; } = 2;

    #endregion

    #region Density presets (applied when user picks Compact/Standard/Spacious)

    /// <summary>Spacing density preset applied after all explicit overrides.</summary>
    public CvSpacing Density { get; set; } = CvSpacing.Standard;

    /// <summary>Apply the spacing values for the given density preset onto this config.</summary>
    public void ApplyDensity(CvSpacing density)
    {
        Density = density;
        switch (density)
        {
            case CvSpacing.Compact:
                HeaderToContentGap   = 6;
                SectionSpacingBefore = 4;
                SectionSpacingAfter  = 5;
                ColumnSectionGap     = 10;
                AchievementLineGap   = 1;
                AvatarSize           = 56;
                break;
            case CvSpacing.Standard:
                HeaderToContentGap   = 10;
                SectionSpacingBefore = 6;
                SectionSpacingAfter  = 8;
                ColumnSectionGap     = 16;
                AchievementLineGap   = 2;
                AvatarSize           = 68;
                break;
            case CvSpacing.Spacious:
                HeaderToContentGap   = 14;
                SectionSpacingBefore = 8;
                SectionSpacingAfter  = 10;
                ColumnSectionGap     = 20;
                AchievementLineGap   = 3;
                AvatarSize           = 76;
                break;
        }
    }

    #endregion
}
