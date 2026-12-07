using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using FluentDocx.Model;
using FluentDocx.CvStudio.Layout;
using FluentDocx.CvStudio.Model;

using static FluentDocx.CvStudio.Tests.CvDocumentInspection;

namespace FluentDocx.CvStudio.Tests;

/// <summary>
/// The timeline CV layout — v7 phase D2.5.
/// </summary>
/// <remarks>
/// <para>
/// The supplied template places its whole design on one anchored group spanning the page.
/// The engine has no coordinates, so what is verified here is the design's *structure*: the
/// same reading order, the same sections, one header per section. It is not a claim that the
/// emitted file resembles the supplied one — §D2.4 records that it cannot.
/// </para>
/// </remarks>
public class TimelineTemplateTests
{
    #region The structure the plan names

    /// <summary>
    /// One header per section, not one per entry. Three education entries produce one
    /// FORMATION header.
    /// </summary>
    [Fact]
    public void TimelineTemplate_EmitsOneHeaderPerSection_NotPerEntry()
    {
        using var doc = Build(SampleModel());

        Assert.Equal(1, CountText(doc, "FORMATION"));
        Assert.Equal(1, CountText(doc, "EXPÉRIENCES PROFESSIONNELLES"));
    }

    /// <summary>The body is two columns: formation on the left, experience on the right.</summary>
    [Fact]
    public void TimelineTemplate_EmitsTheTwoColumnBody()
    {
        using var doc = Build(SampleModel());

        var row = doc.Elements.OfType<WordTable>().Last().Rows.Single();

        Assert.Equal(2, row.Cells.Count);
        Assert.Contains("FORMATION", CellText(row.Cells[0]));
        Assert.Contains("EXPÉRIENCES PROFESSIONNELLES", CellText(row.Cells[1]));
    }

    /// <summary>The name sits beside the contact details, not above them.</summary>
    [Fact]
    public void TimelineTemplate_PutsTheNameBesideTheContact()
    {
        using var doc = Build(SampleModel());

        var row = doc.Elements.OfType<WordTable>().First().Rows.Single();

        Assert.Equal(2, row.Cells.Count);
        Assert.Contains("Benjamin", CellText(row.Cells[0]));
        Assert.Contains("+33 6 12 34 56 78", CellText(row.Cells[1]));
    }

    /// <summary>Every entry carries the timeline dot.</summary>
    [Fact]
    public void TimelineTemplate_MarksEntriesWithTimelineDots()
    {
        using var doc = Build(SampleModel());

        var marked = Paragraphs(doc).Count(p => p.FullText.StartsWith("● "));

        // Three education entries, two experience entries, one skill category, two languages,
        // two interests.
        Assert.Equal(10, marked);
    }

    /// <summary>
    /// The template carries no header above its summary, so none is emitted.
    /// </summary>
    [Fact]
    public void TimelineTemplate_GivesTheSummaryNoHeader()
    {
        using var doc = Build(SampleModel());

        Assert.Equal(0, CountText(doc, "PROFIL"));
        Assert.Contains(Paragraphs(doc), p => p.FullText.Contains("Douze ans"));
    }

    #endregion

    #region Output

    [Fact]
    public void TimelineTemplate_DocxIsValidAgainstTheSchema()
    {
        using var doc = Build(SampleModel());
        var path = TempPath(".docx");

        try
        {
            doc.SaveAs(path);

            using var package = WordprocessingDocument.Open(path, false);
            var errors = new OpenXmlValidator().Validate(package.MainDocumentPart!).ToList();

            Assert.Empty(errors.Select(error => error.Description));
        }
        finally
        {
            TryDelete(path);
        }
    }

    [Fact]
    public void TimelineTemplate_PdfIsAValidPdf()
    {
        using var doc = Build(SampleModel());
        var path = TempPath(".pdf");

        try
        {
            doc.SavePdf(path);

            using var stream = File.OpenRead(path);
            var header = new byte[4];
            stream.ReadExactly(header);

            Assert.Equal(new byte[] { (byte)'%', (byte)'P', (byte)'D', (byte)'F' }, header);
        }
        finally
        {
            TryDelete(path);
        }
    }

    #endregion

    #region What is left out

    /// <summary>A section with neither content nor label is not emitted at all.</summary>
    [Fact]
    public void TimelineTemplate_OmitsASectionWithNothingInIt()
    {
        var model = new CvDataModel { FirstName = "Benjamin", LastName = "Leroy" };

        using var doc = FluentCvBuilder.For(model)
            .Layout(CvLayoutPreset.TimelineTemplate)
            .SectionLabels(labels => labels.Education = "FORMATION")
            .Build();

        Assert.Equal(0, CountText(doc, "FORMATION"));
        Assert.Empty(doc.Elements.OfType<WordTable>());
    }

    /// <summary>
    /// A label left out costs the header, never the content — the same rule the sectioned
    /// layout follows.
    /// </summary>
    [Fact]
    public void TimelineTemplate_WithoutALabel_RendersTheContentAnyway()
    {
        var model = SampleModel();

        using var doc = FluentCvBuilder.For(model)
            .Layout(CvLayoutPreset.TimelineTemplate)
            .Build();

        Assert.Equal(0, CountText(doc, "FORMATION"));
        Assert.Contains(Paragraphs(doc), p => p.FullText.Contains("Université de Paris 0"));
    }

    #endregion

    #region Helpers

    private static WordDocument Build(CvDataModel model) => FluentCvBuilder.For(model)
        .Layout(CvLayoutPreset.TimelineTemplate)
        .SectionLabels(labels =>
        {
            labels.Contact = "CONTACT";
            labels.Education = "FORMATION";
            labels.Experience = "EXPÉRIENCES PROFESSIONNELLES";
            labels.Skills = "COMPÉTENCES";
            labels.Languages = "LANGUES";
            labels.Interests = "INTÉRÊTS";
        })
        .Build();

    /// <summary>
    /// The supplied template's content: a name, a summary, three education entries, two
    /// experience entries, skills, languages and interests.
    /// </summary>
    private static CvDataModel SampleModel()
    {
        var model = new CvDataModel
        {
            FirstName = "Benjamin",
            LastName = "Leroy",
            Title = "Responsable Ressources Humaines",
            Summary = "Douze ans d'expérience en recrutement et en développement des compétences.",
        };

        model.Contacts.Add(new CvContactItem("Téléphone", "+33 6 12 34 56 78"));
        model.Contacts.Add(new CvContactItem("Email", "benjamin.leroy@example.com"));

        for (var i = 0; i < 3; i++)
        {
            model.Education.Add(new CvEducation
            {
                Institution = $"Université de Paris {i}",
                Degree = "Master RH",
                Field = "Gestion des ressources humaines",
                Location = "Paris",
                StartDate = "2010",
                EndDate = "2012",
            });
        }

        for (var i = 0; i < 2; i++)
        {
            var experience = new CvExperience
            {
                Company = $"Entreprise {i}",
                Role = "Chargé de recrutement",
                Location = "Lyon",
                StartDate = "2015",
                EndDate = "Présent",
            };
            experience.AddAchievement($"Mission {i}");
            model.Experiences.Add(experience);
        }

        model.SkillCategories.Add(new CvSkillCategory
        {
            Name = "Métiers",
            Skills =
            {
                new CvSkill { Name = "Recrutement" },
                new CvSkill { Name = "GPEC" },
            },
        });

        model.Languages.Add(new CvLanguage { Name = "Français", Level = CvProficiencyLevel.Native });
        model.Languages.Add(new CvLanguage { Name = "Anglais", Level = CvProficiencyLevel.Fluent });

        model.Interests.Add("Randonnée");
        model.Interests.Add("Échecs");

        return model;
    }

    #endregion
}