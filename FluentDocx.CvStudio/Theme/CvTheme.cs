using FluentDocx.CvStudio.Layout;

namespace FluentDocx.CvStudio.Theme;

/// <summary>
/// A color/font theme for CV generation. Controls typography, palette, and spacing density.
/// </summary>
public sealed class CvTheme
{
    /// <summary>Main accent color — section icons, progress fills, highlights.</summary>
    public string PrimaryColorHex { get; }

    /// <summary>Secondary/lighter variant — subtle backgrounds.</summary>
    public string SecondaryColorHex { get; }

    /// <summary>Body text color (usually near-black).</summary>
    public string TextColorHex { get; }

    /// <summary>Muted text color — dates, secondary info.</summary>
    public string MutedColorHex { get; }

    /// <summary>Sidebar/panel background fill.</summary>
    public string SidebarBgHex { get; }

    /// <summary>Heading font family name (name, sans-serif, etc.).</summary>
    public string HeadingFont { get; }

    /// <summary>Body text font family name.</summary>
    public string BodyFont { get; }

    /// <summary>Default pt for name/title heading.</summary>
    public double HeadingSize { get; }

    /// <summary>Default pt for body text.</summary>
    public double BodySize { get; }

    /// <summary>Default pt for section labels.</summary>
    public double SectionLabelSize { get; }

    /// <summary>Default pt for date strings.</summary>
    public double DateSize { get; }

    /// <summary>Spacing density preset.</summary>
    public CvSpacing Density { get; }

    internal CvTheme(
        string primaryColorHex,
        string secondaryColorHex,
        string textColorHex,
        string mutedColorHex,
        string sidebarBgHex,
        string headingFont,
        string bodyFont,
        double headingSize,
        double bodySize,
        double sectionLabelSize,
        double dateSize,
        CvSpacing density)
    {
        PrimaryColorHex   = primaryColorHex ?? throw new ArgumentNullException(nameof(primaryColorHex));
        SecondaryColorHex = secondaryColorHex ?? throw new ArgumentNullException(nameof(secondaryColorHex));
        TextColorHex      = textColorHex ?? throw new ArgumentNullException(nameof(textColorHex));
        MutedColorHex     = mutedColorHex ?? throw new ArgumentNullException(nameof(mutedColorHex));
        SidebarBgHex      = sidebarBgHex ?? throw new ArgumentNullException(nameof(sidebarBgHex));
        HeadingFont       = headingFont ?? throw new ArgumentNullException(nameof(headingFont));
        BodyFont          = bodyFont ?? throw new ArgumentNullException(nameof(bodyFont));
        HeadingSize       = headingSize;
        BodySize          = bodySize;
        SectionLabelSize  = sectionLabelSize;
        DateSize          = dateSize;
        Density           = density;
    }

    /// <summary>Creates a theme from hex color codes and font names.</summary>
    internal static CvTheme Create(
        string primaryColorHex,
        string secondaryColorHex,
        string textColorHex = "000000",
        string mutedColorHex = "777777",
        string sidebarBgHex = "F4F8F7",
        string headingFont = "Inter",
        string bodyFont = "Inter",
        double headingSize = 28,
        double bodySize = 10,
        double sectionLabelSize = 11,
        double dateSize = 9,
        CvSpacing density = CvSpacing.Standard)
    {
        return new CvTheme(
            primaryColorHex,
            secondaryColorHex,
            textColorHex,
            mutedColorHex,
            sidebarBgHex,
            headingFont,
            bodyFont,
            headingSize,
            bodySize,
            sectionLabelSize,
            dateSize,
            density);
    }

    internal bool Equals(CvTheme? other)
    {
        if (other is null) return false;
        return PrimaryColorHex == other.PrimaryColorHex &&
               SecondaryColorHex == other.SecondaryColorHex &&
               MutedColorHex   == other.MutedColorHex &&
               SidebarBgHex    == other.SidebarBgHex;
    }
}

/// <summary>Built-in theme presets.</summary>
public static class CvThemes
{
    /// <summary>Navy — classic professional. Deep blue accent, light gray sidebar.</summary>
    public static CvTheme Navy() => CvTheme.Create(
        primaryColorHex: "1B365D",
        secondaryColorHex: "2E5F8A",
        sidebarBgHex: "F0F2F5",
        headingFont: "Garamond",
        bodyFont: "Calibri");

    /// <summary>Charcoal — minimal black. Monochrome with subtle gray contrast.</summary>
    public static CvTheme Charcoal() => CvTheme.Create(
        primaryColorHex: "2D2D2D",
        secondaryColorHex: "555555",
        sidebarBgHex: "FAFAFA",
        headingFont: "Merriweather",
        bodyFont: "Lato");

    /// <summary>SageTeal — fresh green-blue accent. Natural, modern feel.</summary>
    public static CvTheme SageTeal() => CvTheme.Create(
        primaryColorHex: "2B6B6E",
        secondaryColorHex: "5DAE9F",
        sidebarBgHex: "F4F8F7",
        headingFont: "Playfair Display",
        bodyFont: "Open Sans");

    /// <summary>CoralTerracotta — warm coral/terracotta accent. Bold, creative.</summary>
    public static CvTheme CoralTerracotta() => CvTheme.Create(
        primaryColorHex: "C75B39",
        secondaryColorHex: "E8956A",
        sidebarBgHex: "FFF5F0",
        headingFont: "Lora",
        bodyFont: "Roboto");

    /// <summary>ExecutiveBlue — corporate blue. Clean, authoritative.</summary>
    public static CvTheme ExecutiveBlue() => CvTheme.Create(
        primaryColorHex: "0D47A1",
        secondaryColorHex: "4285F4",
        sidebarBgHex: "E8F0FE",
        headingFont: "Georgia",
        bodyFont: "Arial");

    /// <summary>Minimalist — pure black and white. No accent color.</summary>
    public static CvTheme Minimalist() => CvTheme.Create(
        primaryColorHex: "000000",
        secondaryColorHex: "CCCCCC",
        sidebarBgHex: "FFFFFF",
        headingFont: "Courier New",
        bodyFont: "Times New Roman");

    /// <summary>Reference template theme — exact from the Modern Professional CV reference.</summary>
    public static CvTheme ReferenceTemplate() => CvTheme.Create(
        primaryColorHex: "000000",      // solid black icons + headings
        secondaryColorHex: "AAAAAA",     // subtle dividers
        textColorHex: "000000",          // body text black
        mutedColorHex: "777777",         // dates muted gray
        sidebarBgHex: "FFFFFF",          // clean white background (no sidebar shading)
        headingFont: "Inter",            // Inter for name/title + section labels
        bodyFont: "Inter",               // single font family throughout
        headingSize: 28,                 // name size
        bodySize: 10,                    // body text
        sectionLabelSize: 11,            // section labels (ABOUT ME, etc.)
        dateSize: 9,                     // date strings
        density: CvSpacing.Standard);

    /// <summary>
    /// Calibri at 26 / 15 / 11 / 10 pt in black — the typography the supplied template uses.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The template names no colour anywhere, so every colour here is black or the default
    /// grey for a date. It is also the only theme whose fonts are free in <c>.docx</c>: a
    /// <c>.docx</c> merely names a family and lets the reader resolve it, so Calibri costs
    /// nothing there. It is <em>not</em> bundled for <c>.pdf</c> — see §G.4 of the v7 plan.
    /// </para>
    /// </remarks>
    public static CvTheme CalibriMinimal() => CvTheme.Create(
        primaryColorHex: "000000",
        secondaryColorHex: "000000",
        textColorHex: "000000",
        mutedColorHex: "000000",
        sidebarBgHex: "FFFFFF",
        headingFont: "Calibri",
        bodyFont: "Calibri",
        headingSize: 26,
        bodySize: 11,
        sectionLabelSize: 15,
        dateSize: 10,
        density: CvSpacing.Standard);

    /// <summary>Custom theme from provided hex colors and font names.</summary>
    public static CvTheme Custom(
        string primaryColorHex,
        string secondaryColorHex,
        string? textColorHex = null,
        string? mutedColorHex = null,
        string? sidebarBgHex = null,
        string headingFont = "Inter",
        string bodyFont = "Inter",
        double headingSize = 28,
        double bodySize = 10,
        CvSpacing density = CvSpacing.Standard)
    {
        return CvTheme.Create(
            primaryColorHex: primaryColorHex,
            secondaryColorHex: secondaryColorHex,
            textColorHex: textColorHex ?? "000000",
            mutedColorHex: mutedColorHex ?? "777777",
            sidebarBgHex: sidebarBgHex ?? "F4F8F7",
            headingFont: headingFont,
            bodyFont: bodyFont,
            headingSize: headingSize,
            bodySize: bodySize,
            sectionLabelSize: 11,
            dateSize: 9,
            density: density);
    }
}
