using FluentDocx.Model;

namespace FluentDocx.CvStudio;

/// <summary>A titled section of bullets in a <see cref="CvClassicSpec"/>.</summary>
/// <param name="Title">The section heading, rendered bold and centred in the section colour.</param>
/// <param name="Bullets">One bullet per entry, rendered as a list item; mutable so
/// <see cref="CvClassicTemplate.Extract"/> can fill it from a loaded source.</param>
public sealed record CvSection(string Title, List<string> Bullets);

/// <summary>
/// The content of a classic single-column CV: a name, a subtitle, a contact line and the
/// titled sections of bullets below them.
/// </summary>
/// <remarks>
/// <para>
/// Filled in by object initializer; <see cref="Sections"/> is a collection-initialiser
/// target, so a spec reads as the CV itself:
/// </para>
/// <example>
/// <code>
/// var spec = new CvClassicSpec
/// {
///     Name = "Jeanne Martin",
///     Subtitle = "Candidature : Conducteur de navette entreprise",
///     Contact = "Email : jeanne.martin@example.com",
///     Sections = { new CvSection("PROFIL", new[] { "20 ans d'expérience." }) },
/// };
/// var doc = CvClassicTemplate.Build(spec);
/// </code>
/// </example>
/// </remarks>
public sealed class CvClassicSpec
{
    /// <summary>The section-heading colour when none is given — the navy of the worked example.</summary>
    public const string DefaultSectionColorHex = "1F3B5F";

    /// <summary>The candidate's name, at heading size, bold and centred.</summary>
    public string Name { get; set; } = string.Empty;

    /// <summary>The line under the name — the applied role, bold and centred.</summary>
    public string Subtitle { get; set; } = string.Empty;

    /// <summary>The contact line under the subtitle, centred and muted in size.</summary>
    public string Contact { get; set; } = string.Empty;

    /// <summary>The section-heading colour as a six-digit hex, navy by default.</summary>
    public string SectionColorHex { get; set; } = DefaultSectionColorHex;

    /// <summary>
    /// The bullets' left indent in points, or null for the template's fixed geometry.
    /// </summary>
    public double? BulletLeftIndent { get; set; }

    /// <summary>The bullets' hanging indent in points, or null for the fixed one.</summary>
    public double? BulletHangingIndent { get; set; }

    /// <summary>
    /// The space before each section title, in points — the separation between two
    /// sections. Null keeps the template geometry, where the collapse between bullets
    /// already leaves the default paragraph space ahead of a title.
    /// </summary>
    public double? SectionSpacingBefore { get; set; }

    /// <summary>The sections, in order, each a heading followed by its bullets.</summary>
    public List<CvSection> Sections { get; } = new();
}

/// <summary>
/// The classic single-column CV template: name, subtitle, contact line, then titled
/// sections of bullets — the layout the shuttle-driver CV was written with, kept here
/// so the next CV reuses it instead of rewriting it.
/// </summary>
/// <remarks>
/// <para>
/// This is the simplest of the templates: no table columns, no themes, no labels —
/// paragraphs and list items only. Bullets carry contextual spacing when serialised, so
/// consecutive bullets stay a tight block the way Word's own List Bullet style keeps it.
/// </para>
/// </remarks>
public static class CvClassicTemplate
{
    /// <summary>
    /// Reads an existing CV back into a spec — the first half of the workflow: the original
    /// CV is the source of the facts, the spec is what the template rebuilds from.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The mapping reads the source the way a person scans it: the first line is the name,
    /// the line carrying an <c>@</c> is the contact, the bold lines above the first section
    /// header are the subtitle, every bold capitals line opens a section, and the plain
    /// lines under a header are its bullets. Blank lines are ignored. What cannot be read
    /// this way — the job-targeted framing (profile, strengths, motivation) — is authored
    /// into the spec by whoever retargets the CV, not invented here.
    /// </para>
    /// </remarks>
    /// <param name="source">The loaded original CV. Cannot be null.</param>
    /// <returns>A spec carrying everything the source states.</returns>
    public static CvClassicSpec Extract(WordDocument source)
    {
        ArgumentNullException.ThrowIfNull(source);

        var spec = new CvClassicSpec();
        var lines = source.Elements.OfType<WordParagraph>()
            .Where(p => !string.IsNullOrWhiteSpace(p.FullText))
            .ToList();
        if (lines.Count == 0)
            return spec;

        spec.Name = lines[0].FullText.Trim();
        var contact = lines.FirstOrDefault(p => p.FullText.Contains('@'));
        if (contact is not null)
            spec.Contact = contact.FullText.Trim();

        var firstHeader = lines.FirstOrDefault(IsSectionHeader)?.FullText;
        foreach (var line in lines.Skip(1))
        {
            if (line.FullText == firstHeader)
                break;
            if (line.FullText == spec.Contact)
                continue;
            if (line.Bold && !IsSectionHeader(line))
                spec.Subtitle = string.IsNullOrEmpty(spec.Subtitle)
                    ? line.FullText.Trim()
                    : $"{spec.Subtitle} – {line.FullText.Trim()}";
        }

        CvSection? current = null;
        foreach (var line in lines)
        {
            if (IsSectionHeader(line))
            {
                current = new CvSection(line.FullText.Trim(), []);
                spec.Sections.Add(current);
            }
            else if (current is not null && line.FullText != spec.Contact)
            {
                current.Bullets.Add(line.FullText.Trim());
            }
        }

        return spec;
    }

    /// <summary>A section header is a bold line written in capitals.</summary>
    private static bool IsSectionHeader(WordParagraph line)
        => line.Bold && line.FullText.Trim() == line.FullText.Trim().ToUpperInvariant();

    /// <summary>
    /// The whole workflow in one call: load the original CV, read its facts into a spec and
    /// rebuild them as a template document — ready for <c>SaveAs</c>.
    /// </summary>
    /// <param name="sourcePath">Path to the original <c>.docx</c>.</param>
    /// <returns>A populated document.</returns>
    public static WordDocument BuildFrom(string sourcePath)
        => Build(Extract(WordDocument.Load(sourcePath)));

    /// <summary>
    /// The whole workflow in one call, from an already-open stream.
    /// </summary>
    /// <param name="source">Stream holding the original <c>.docx</c>.</param>
    /// <returns>A populated document.</returns>
    public static WordDocument BuildFrom(Stream source)
        => Build(Extract(WordDocument.Load(source)));

    /// <summary>Renders the spec as a <see cref="WordDocument"/>, ready to save.</summary>
    /// <param name="spec">The CV content. Cannot be null.</param>
    /// <returns>A populated document.</returns>
    public static WordDocument Build(CvClassicSpec spec)
    {
        ArgumentNullException.ThrowIfNull(spec);

        var doc = WordDocument.Create();

        doc.AddParagraph(p =>
        {
            p.Text = spec.Name;
            p.Bold = true;
            p.FontSize = 22;
            p.Alignment = WordAlignment.Center;
        });

        doc.AddParagraph(p =>
        {
            p.Text = spec.Subtitle;
            p.Bold = true;
            p.FontSize = 13;
            p.Alignment = WordAlignment.Center;
        });

        doc.AddParagraph(p =>
        {
            p.Text = spec.Contact;
            p.FontSize = 10;
            p.Alignment = WordAlignment.Center;
        });

        foreach (var section in spec.Sections)
        {
            doc.AddParagraph(p =>
            {
                p.Text = section.Title;
                p.Bold = true;
                p.FontSize = 12;
                p.Color = WordColor.FromHex(spec.SectionColorHex);
                if (spec.SectionSpacingBefore is double spacing)
                    p.SpacingBefore = spacing;
            });

            foreach (var bullet in section.Bullets)
                doc.AddBullet(item =>
                {
                    item.Text = bullet;
                    item.LeftIndent = spec.BulletLeftIndent;
                    item.HangingIndent = spec.BulletHangingIndent;
                });
        }

        return doc;
    }
}