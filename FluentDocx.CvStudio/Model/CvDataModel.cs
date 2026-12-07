namespace FluentDocx.CvStudio.Model;

/// <summary>Strongly typed CV/resume data model.</summary>
/// <remarks>
/// All sections are top-level types for easy access from external code.
/// Use the aggregate root or configure individual collections directly.
/// </remarks>
public sealed class CvDataModel
{
    #region Profile

    /// <summary>First name.</summary>
    public string FirstName { get; set; } = string.Empty;

    /// <summary>Last name.</summary>
    public string LastName { get; set; } = string.Empty;

    /// <summary>Job title / headline (e.g. "Senior Software Engineer").</summary>
    public string Title { get; set; } = string.Empty;

    /// <summary>Short professional summary paragraph.</summary>
    public string Summary { get; set; } = string.Empty;

    /// <summary>
    /// The words the section headers carry. A renderer that hardcoded them could only ever
    /// produce one language; these are the caller's.
    /// </summary>
    public CvSectionLabels Labels { get; } = new();

    /// <summary>File path to avatar image, or null.</summary>
    public string? AvatarPath { get; set; }

    /// <summary>Raw avatar bytes, or null (use AvatarPath instead).</summary>
    public byte[]? AvatarBytes { get; set; }

    /// <summary>Avatar format hint: "png", "jpeg", etc.</summary>
    public string? AvatarFormat { get; set; }

    #endregion

    #region Contact

    /// <summary>Contact items (phone, email, address, website, etc.).</summary>
    public List<CvContactItem> Contacts { get; } = new();

    #endregion

    #region Experience

    /// <summary>Work experience entries, ordered chronologically (oldest first).</summary>
    public List<CvExperience> Experiences { get; } = new();

    #endregion

    #region Education

    /// <summary>Education entries, ordered chronologically (oldest first).</summary>
    public List<CvEducation> Education { get; } = new();

    #endregion

    #region Skills

    /// <summary>Skill categories, each containing named skills with proficiency ratings.</summary>
    public List<CvSkillCategory> SkillCategories { get; } = new();

    #endregion

    #region Languages

    /// <summary>Languages spoken by the candidate.</summary>
    public List<CvLanguage> Languages { get; } = new();

    #endregion

    #region Projects

    /// <summary>Notable projects.</summary>
    public List<CvProject> Projects { get; } = new();

    #endregion

    #region Certifications

    /// <summary>Certifications and credentials.</summary>
    public List<CvCertification> Certifications { get; } = new();

    /// <summary>Interests or hobbies, one per line.</summary>
    public List<string> Interests { get; } = new();

    #endregion
}

/// <summary>A single contact item (phone, email, address, website, etc.).</summary>
public sealed class CvContactItem
{
    /// <summary>Label / icon name (e.g. "Phone", "Email").</summary>
    public string Label { get; set; } = string.Empty;

    /// <summary>The actual contact value.</summary>
    public string Value { get; set; } = string.Empty;

    /// <summary>Optional hyperlink for the contact (e.g. mailto:). </summary>
    public string? Hyperlink { get; set; }

    /// <summary>Creates a contact from label and value.</summary>
    public CvContactItem(string label, string value)
    {
        Label = label ?? string.Empty;
        Value = value ?? string.Empty;
    }

    /// <summary>Creates a single-value contact (no label).</summary>
    public CvContactItem(string value) : this(string.Empty, value) { }
}

/// <summary>A work experience entry.</summary>
public sealed class CvExperience
{
    /// <summary>Company / organization name.</summary>
    public string Company { get; set; } = string.Empty;

    /// <summary>Office location.</summary>
    public string Location { get; set; } = string.Empty;

    /// <summary>Job role / title.</summary>
    public string Role { get; set; } = string.Empty;

    /// <summary>Start date (e.g. "Jan 2014").</summary>
    public string StartDate { get; set; } = string.Empty;

    /// <summary>End date (e.g. "Present" or a date).</summary>
    public string EndDate { get; set; } = string.Empty;

    /// <summary>Achievement bullet points.</summary>
    public List<string> Achievements { get; } = new();

    /// <summary>Adds an achievement bullet point.</summary>
    public void AddAchievement(string achievement) => Achievements.Add(achievement ?? string.Empty);
}

/// <summary>An education entry (degree, university, etc.).</summary>
public sealed class CvEducation
{
    /// <summary>Institution / university name.</summary>
    public string Institution { get; set; } = string.Empty;

    /// <summary>Degree (e.g. "Bachelor of Science").</summary>
    public string Degree { get; set; } = string.Empty;

    /// <summary>Field of study.</summary>
    public string Field { get; set; } = string.Empty;

    /// <summary>Institution location.</summary>
    public string Location { get; set; } = string.Empty;

    /// <summary>Start date.</summary>
    public string StartDate { get; set; } = string.Empty;

    /// <summary>End date.</summary>
    public string EndDate { get; set; } = string.Empty;

    /// <summary>Honors / awards (e.g. "summa cum laude").</summary>
    public string? Honors { get; set; }

    /// <summary>GPA value.</summary>
    public string GPA { get; set; } = string.Empty;
}

/// <summary>A category of related skills.</summary>
public sealed class CvSkillCategory
{
    /// <summary>Category name (e.g. "Programming Languages", "Frameworks").</summary>
    public string Name { get; set; } = string.Empty;

    /// <summary>Named skills in this category.</summary>
    public List<CvSkill> Skills { get; } = new();
}

/// <summary>A single skill with proficiency rating and visual indicator type.</summary>
public sealed class CvSkill
{
    /// <summary>Skill name (e.g. "C#", "JavaScript").</summary>
    public string Name { get; set; } = string.Empty;

    /// <summary>Proficiency level from 0 to 100.</summary>
    public int Proficiency { get; set; }

    /// <summary>Visual indicator type for this skill (default Bar).</summary>
    public CvIndicatorType Indicator { get; set; } = CvIndicatorType.Bar;
}

/// <summary>A spoken language with proficiency level.</summary>
public sealed class CvLanguage
{
    /// <summary>Language name (e.g. "French", "English").</summary>
    public string Name { get; set; } = string.Empty;

    /// <summary>Proficiency level.</summary>
    public CvProficiencyLevel Level { get; set; }

    /// <summary>Returns the name for display.</summary>
    public override string ToString() => Name;
}

/// <summary>A notable project.</summary>
public sealed class CvProject
{
    /// <summary>Project name.</summary>
    public string Name { get; set; } = string.Empty;

    /// <summary>Project URL.</summary>
    public string Url { get; set; } = string.Empty;

    /// <summary>Short description of the project.</summary>
    public string Description { get; set; } = string.Empty;

    /// <summary>Technologies used.</summary>
    public List<string> Technologies { get; } = new();

    /// <summary>Adds a technology to this project.</summary>
    public void AddTechnology(string tech) => Technologies.Add(tech ?? string.Empty);
}

/// <summary>A certification or credential.</summary>
public sealed class CvCertification
{
    /// <summary>Certification name (e.g. "AWS Solutions Architect").</summary>
    public string Name { get; set; } = string.Empty;

    /// <summary>Issuing organization (e.g. "Amazon Web Services").</summary>
    public string Issuer { get; set; } = string.Empty;

    /// <summary>Date obtained.</summary>
    public string Date { get; set; } = string.Empty;

    /// <summary>Credential URL or ID.</summary>
    public string? CredentialUrl { get; set; }
}

/// <summary>Visual proficiency indicator type.</summary>
public enum CvIndicatorType
{
    /// <summary>Progress bar — shaded fill proportional to proficiency (0–100).</summary>
    Bar,

    /// <summary>Dot rating — 5 squares filled based on proficiency level.</summary>
    Dot,

    /// <summary>Pill / tag — colored background label with skill name.</summary>
    Pill,
}

/// <summary>Proficiency levels for languages and other skills.</summary>
public enum CvProficiencyLevel
{
    /// <summary>Beginner level.</summary>
    Beginner,

    /// <summary>Intermediate level.</summary>
    Intermediate,

    /// <summary>Advanced level.</summary>
    Advanced,

    /// <summary>Fluent level.</summary>
    Fluent,

    /// <summary>Native / mother-tongue level.</summary>
    Native,
}
