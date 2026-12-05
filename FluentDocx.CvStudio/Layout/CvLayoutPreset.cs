namespace FluentDocx.CvStudio.Layout;

/// <summary>Predefined CV layout archetypes.</summary>
public enum CvLayoutPreset
{
    /// <summary>Reference template — exact "Modern Professional" from the design spec (Phase 1 target).</summary>
    ReferenceTemplate,

    /// <summary>Executive — centered name banner, left sidebar, right main column.</summary>
    Executive,

    /// <summary>Sidebar left — name/contact in left sidebar, content on right.</summary>
    SidebarLeft,

    /// <summary>Sidebar right — name/contact top-left banner, skills/languages in right column.</summary>
    SidebarRight,

    /// <summary>Compact — slim sidebar, single-line experience items, smaller font.</summary>
    Compact,

    /// <summary>Classic — traditional two-column academic layout, no sidebar shading.</summary>
    Classic,
}
