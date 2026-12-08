using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.CvStudio.Layout;
using FluentDocx.CvStudio.Model;
using FluentDocx.CvStudio.Theme;

using static FluentDocx.CvStudio.Tests.CvDocumentInspection;

namespace FluentDocx.CvStudio.Tests;

/// <summary>
/// The sectioned CV layout — v7 phase D2.2, rebuilt against the supplied file rather than
/// against a description of it.
/// </summary>
/// <remarks>
/// <para>
/// The template's dividers are per-<em>cell</em> borders and its name is one paragraph carrying
/// two runs. Both are asserted here against what was emitted, not against the layout's intent.
/// </para>
/// <para>
/// Two things in the file are not reachable and are not claimed: the five anchored groups that
/// draw its vertical rules, and the tab stops that hold its skills and interests columns apart.
/// </para>
/// </remarks>
public class SectionedTemplateTests
{
    #region The name

    /// <summary>
    /// The name is centred, uppercased, and tracked — its letters space-separated — with the
    /// last name following the tracked first name.
    /// </summary>
    [Fact]
    public void SectionedTemplate_TracksTheFirstNameAndCentresTheName()
    {
        using var doc = Build(SampleModel());

        var name = doc.Elements.OfType<WordParagraph>().First();

        // The template stores the tracked run with a trailing space, so the two runs join
        // with a single space between them.
        Assert.Equal("B E N J A M I N LEROY", name.FullText);
        Assert.Equal(WordAlignment.Center, name.Alignment);
    }

    #endregion

    #region The one table

    /// <summary>
    /// One header per section, not one per entry. Three education entries and two experience
    /// entries produce one header each.
    /// </summary>
    [Fact]
    public void SectionedTemplate_EmitsOneHeaderPerSection_NotPerEntry()
    {
        using var doc = Build(SampleModel());

        Assert.Equal(1, CountText(doc, "FORMATION"));
        Assert.Equal(1, CountText(doc, "EXPÉRIENCES PROFESSIONNELLES"));
    }

    /// <summary>The labels are the caller's, not the renderer's.</summary>
    [Fact]
    public void SectionedTemplate_UsesTheLabelsItWasGiven()
    {
        using var doc = FluentCvBuilder.For(SampleModel())
            .Layout(CvLayoutPreset.SectionedTemplate)
            .Theme(CvThemes.CalibriMinimal())
            .SectionLabels(labels =>
            {
                labels.Education = "Bildung";
                labels.Experience = "Berufserfahrung";
            })
            .Build();

        Assert.Equal(1, CountText(doc, "Bildung"));
        Assert.Equal(1, CountText(doc, "Berufserfahrung"));
        Assert.Equal(0, CountText(doc, "FORMATION"));
    }

    /// <summary>
    /// The template builds its block from one table: the two column labels, the summary beside
    /// the contact details, then one row per formation entry.
    /// </summary>
    [Fact]
    public void SectionedTemplate_BuildsItsBlockFromOneTable()
    {
        using var doc = Build(SampleModel());

        // Three education entries — two ruled rows and one spanning the last. The experience
        // entries and the footer are tables of their own, so this is the first, not the only.
        var table = doc.Elements.OfType<WordTable>().First();

        Assert.Equal(5, table.Rows.Count);
        Assert.Equal(2, table.Rows[0].Cells.Count);
        Assert.Equal(2, table.Rows[1].Cells.Count);
        Assert.Equal(2, table.Rows[2].Cells.Count);
        Assert.Equal(2, table.Rows[3].Cells.Count);
    }

    /// <summary>The last formation entry spans both columns, as the template's does.</summary>
    [Fact]
    public void SectionedTemplate_SpansTheLastEntryAcrossBothColumns()
    {
        using var doc = Build(SampleModel());

        var table = doc.Elements.OfType<WordTable>().First();
        var last = table.Rows.Last();

        var cell = Assert.Single(last.Cells);
        Assert.Equal(2, cell.ColSpan);
    }

    /// <summary>The date rides in the cell beside the entry, not on a paragraph of its own.</summary>
    [Fact]
    public void SectionedTemplate_PutsTheDateBesideTheEntry()
    {
        using var doc = Build(SampleModel());

        var table = doc.Elements.OfType<WordTable>().First();
        var date = table.Rows[2].Cells[1].Elements.OfType<WordParagraph>().Single();

        Assert.Equal("2010 – 2012", date.FullText);
        Assert.Equal(WordAlignment.Right, date.Alignment);
    }

    #endregion

    #region The rules

    /// <summary>
    /// The dividers are per-side cell borders: a rule on one side of a cell, and nothing on the
    /// sides the template did not rule.
    /// </summary>
    [Fact]
    public void SectionedTemplate_DrawsItsRulesAsCellBorders()
    {
        using var doc = Build(SampleModel());
        var path = TempPath(".docx");

        try
        {
            doc.SaveAs(path);

            using var package = WordprocessingDocument.Open(path, false);
            var borders = package.MainDocumentPart!.Document!.Body!
                .Descendants<TableCellBorders>().ToList();

            // Two label cells ruled above, two summary cells ruled below, two formation cells
            // ruled above, and the spanning entry ruled below.
            Assert.Equal(7, borders.Count);

            // The ruled side is single; the sides the template did not rule are present but
            // nil — an absent side would inherit from the table style instead.
            var first = borders[0];
            Assert.Equal("single", first.TopBorder?.Val?.ToString()?.ToLowerInvariant());
            Assert.Equal("nil", first.BottomBorder?.Val?.ToString()?.ToLowerInvariant());
            Assert.Equal("nil", first.LeftBorder?.Val?.ToString()?.ToLowerInvariant());
        }
        finally
        {
            TryDelete(path);
        }
    }

    /// <summary>
    /// A cell carries exactly one <c>w:tcPr</c>. It used to prepend one for the span, one for
    /// the shading and one for the borders, so a cell carrying all three was invalid.
    /// </summary>
    [Fact]
    public void SectionedTemplate_EmitsOneCellPropertiesPerCell()
    {
        using var doc = Build(SampleModel());
        var path = TempPath(".docx");

        try
        {
            doc.SaveAs(path);

            using var package = WordprocessingDocument.Open(path, false);
            var cells = package.MainDocumentPart!.Document!.Body!
                .Descendants<TableCell>().ToList();

            Assert.NotEmpty(cells);

            // A cell with nothing to declare carries no w:tcPr at all; what must never happen
            // is a cell carrying more than one.
            var over = cells
                .Where(cell => cell.Elements<TableCellProperties>().Count() > 1)
                .ToList();

            Assert.Empty(over);
        }
        finally
        {
            TryDelete(path);
        }
    }

    /// <summary>The layout emits no paragraph borders — the template has none.</summary>
    [Fact]
    public void SectionedTemplate_DrawsNoParagraphBorders()
    {
        using var doc = Build(SampleModel());
        var path = TempPath(".docx");

        try
        {
            doc.SaveAs(path);

            using var package = WordprocessingDocument.Open(path, false);
            var xml = package.MainDocumentPart!.Document!.Body!.OuterXml;

            Assert.DoesNotContain("<w:pBdr", xml);
        }
        finally
        {
            TryDelete(path);
        }
    }

    #endregion

    #region Typography

    /// <summary>
    /// The theme the template's typography lives in: Calibri at 26 / 15 / 11 / 10 pt, with no
    /// accent colour — the template names none.
    /// </summary>
    [Fact]
    public void CalibriMinimal_NamesTheTemplatesTypography()
    {
        var theme = CvThemes.CalibriMinimal();

        Assert.Equal("Calibri", theme.HeadingFont);
        Assert.Equal("Calibri", theme.BodyFont);
        Assert.Equal(26, theme.HeadingSize);
        Assert.Equal(15, theme.SectionLabelSize);
        Assert.Equal(11, theme.BodySize);
        Assert.Equal(10, theme.DateSize);
        Assert.Equal("000000", theme.PrimaryColorHex);
        Assert.Equal("000000", theme.TextColorHex);
    }

    #endregion

    #region Output

    [Fact]
    public void SectionedTemplate_DocxIsValidAgainstTheSchema()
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
    public void SectionedTemplate_PdfIsAValidPdf()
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

    /// <summary>A model with nothing in it still produces a document.</summary>
    [Fact]
    public void SectionedTemplate_WithoutContent_StillBuilds()
    {
        var model = new CvDataModel();

        using var doc = FluentCvBuilder.For(model)
            .Layout(CvLayoutPreset.SectionedTemplate)
            .Build();

        Assert.NotEmpty(doc.Elements);
    }

    /// <summary>
    /// A label left out costs the header, never the content — a section still renders what the
    /// caller put in it.
    /// </summary>
    [Fact]
    public void SectionedTemplate_WithoutALabel_RendersTheContentAnyway()
    {
        var model = SampleModel();

        using var doc = FluentCvBuilder.For(model)
            .Layout(CvLayoutPreset.SectionedTemplate)
            .Theme(CvThemes.CalibriMinimal())
            .Build();

        Assert.Equal(0, CountText(doc, "FORMATION"));
        Assert.Contains(Paragraphs(doc), paragraph => paragraph.FullText.Contains("Master RH"));
    }

    #endregion

    #region Helpers

    private static WordDocument Build(CvDataModel model) => FluentCvBuilder.For(model)
        .Layout(CvLayoutPreset.SectionedTemplate)
        .Theme(CvThemes.CalibriMinimal())
        .SectionLabels(labels =>
        {
            labels.Profile = "PROFIL";
            labels.Contact = "CONTACT";
            labels.Education = "FORMATION";
            labels.Experience = "EXPÉRIENCES PROFESSIONNELLES";
            labels.SkillsAndLanguages = "COMPÉTENCES & LANGUES";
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
                Institution = "Université de Paris",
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
                Company = "Concordia",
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