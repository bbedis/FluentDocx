namespace FluentDocx.CvStudio.Model;

/// <summary>
/// The words a CV's section headers carry.
/// </summary>
/// <remarks>
/// <para>
/// A renderer that hardcodes its section labels can only ever produce one language, which
/// is why a CV written in another one could not be produced at all. These are data so the
/// caller chooses the words.
/// </para>
/// <para>
/// A label left <see langword="null"/> means the section has no header. Its content still
/// renders — a label is what names a section, not what decides whether the section exists,
/// so leaving one out never costs the caller their content.
/// </para>
/// </remarks>
public sealed class CvSectionLabels
{
    /// <summary>The header above the candidate's profile.</summary>
    public string? Profile { get; set; }

    /// <summary>The header above the contact details.</summary>
    public string? Contact { get; set; }

    /// <summary>The header above the education entries.</summary>
    public string? Education { get; set; }

    /// <summary>The header above the work experience entries.</summary>
    public string? Experience { get; set; }

    /// <summary>The header above a column holding both skills and languages.</summary>
    public string? SkillsAndLanguages { get; set; }

    /// <summary>
    /// The header above the skills, on their own. A layout whose skills and languages are
    /// separate sections reads this rather than <see cref="SkillsAndLanguages"/>.
    /// </summary>
    public string? Skills { get; set; }

    /// <summary>The header above the languages, on their own.</summary>
    public string? Languages { get; set; }

    /// <summary>The header above the interests column.</summary>
    public string? Interests { get; set; }
}