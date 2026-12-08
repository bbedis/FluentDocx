using System.Diagnostics;
using Bogus;
using Xunit.Abstractions;

namespace FluentDocx.CvStudio.Tests;

/// <summary>
/// The classic template's worked example: the shuttle-driver CV, built from its spec and
/// saved where it lives. This is the whole point of the template — fill the spec, build,
/// save — kept as one test so the CV regenerates itself with every run of the suite.
/// </summary>
/// <remarks>
/// <para>
/// Everything the template can do beyond this (extracting an existing CV, indent setters,
/// round trips) is tested in <see cref="CvClassicTemplateWorkflowTests"/>.
/// </para>
/// </remarks>
public class CvClassicTemplateTests
{
    /// <summary>Where the built CV lands.</summary>
    public string TargetPath = $"{Path.GetTempPath()}/{Guid.NewGuid():N}.docx";

    /// <summary>
    /// The shuttle-driver CV as the spec it was written from: name, subtitle, contact line,
    /// then the seven titled sections with every bullet they carry — the exact content of
    /// <see cref="TargetPath"/>, kept here so the next CV is a copy of this spec and not
    /// a rewrite of the chain.
    /// </summary>
    public static CvClassicSpec ChauffeurNavetteSpec()
    {
        // Bogus data, never a real person's: the repo holds the template's shape, not
        // anybody's CV. Section titles and bullet counts stay — they are the template;
        // names, contacts and sentences are generated fresh on every run.
        var faker = new Faker("fr");
        return new CvClassicSpec
        {
            Name = faker.Name.FullName(),
            Subtitle = $"Candidature : {faker.Name.JobTitle()}",
            Contact = $"Email : {faker.Internet.Email()}  |  Tél. : {faker.Phone.PhoneNumber()}  |  Ville : {faker.Address.City()}",
            BulletLeftIndent = 0,
            BulletHangingIndent = 0,
            SectionSpacingBefore = 15,
            Sections =
            {
                new CvSection("PROFIL", Sentences(faker, 3)),
                new CvSection("ATOUTS POUR LE POSTE", Sentences(faker, 5)),
                new CvSection("PERMIS ET HABILITATIONS", Sentences(faker, 3)),
                new CvSection("EXPÉRIENCE PROFESSIONNELLE — 20 ANS", Sentences(faker, 6)),
                new CvSection("FORMATION", Sentences(faker, 3)),
                new CvSection("LANGUES", Sentences(faker, 2)),
                new CvSection("MOTIVATION", Sentences(faker, 1)),
            },
        };
    }

    /// <summary>N random sentences as the bullet list Bogus gives one at a time.</summary>
    private static List<string> Sentences(Faker faker, int count) =>
        [.. Enumerable.Range(0, count).Select(_ => faker.Lorem.Sentence())];

    [Fact]
    public void Build_TheChauffeurCv_AndSaveItToDownloads()
    {
        CvClassicTemplate.Build(ChauffeurNavetteSpec()).SaveAs(TargetPath);

        Assert.True(new FileInfo(TargetPath).Length > 0, "the CV was not written");
    }
}