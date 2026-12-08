using Bogus;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

using static FluentDocx.CvStudio.Tests.CvDocumentInspection;

namespace FluentDocx.CvStudio.Tests;

/// <summary>
/// Everything the classic template does around its worked example: the shape it renders,
/// the indent setter, the extract half of the workflow and the round trips — so
/// <see cref="CvClassicTemplateTests"/> can stay the one test that builds and saves.
/// </summary>
public class CvClassicTemplateWorkflowTests
{
    private static CvClassicSpec SampleSpec()
    {
        var faker = new Faker("fr");
        return new CvClassicSpec
        {
            Name = faker.Name.FullName(),
            Subtitle = $"Candidature : {faker.Name.JobTitle()}",
            Contact = $"Email : {faker.Internet.Email()}  |  Tél. : {faker.Phone.PhoneNumber()}  |  Ville : {faker.Address.City()}",
            Sections =
            {
                new CvSection("PROFIL", [faker.Lorem.Sentence(), faker.Lorem.Sentence()]),
                new CvSection("PERMIS ET HABILITATIONS", [faker.Lorem.Sentence()]),
            },
        };
    }

    /// <summary>A synthetic source CV in the shape the original 2025-2 file has: bold name,
    /// bold email line, bold non-caps title lines, bold caps section headers, plain bullet
    /// lines between them, blank lines ignored. Bogus data — the values come back so the
    /// tests assert against what was generated, not against hardcoded people.</summary>
    private static (WordDocument Doc, string Name, string Email, string Title, string Years) SyntheticSource()
    {
        var faker = new Faker("fr");
        var name = faker.Name.FullName();
        var email = faker.Internet.Email();
        var title = faker.Name.JobTitle();
        var years = $"{faker.Random.Number(5, 25)} ans d'expérience";

        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Text = name; p.Bold = true; });
        doc.AddParagraph(p => { p.Text = $"Email : {email}"; p.Bold = true; });
        doc.AddParagraph(p => { p.Text = ""; });
        doc.AddParagraph(p => { p.Text = title; p.Bold = true; });
        doc.AddParagraph(p => { p.Text = years; p.Bold = true; });
        doc.AddParagraph(p => { p.Text = ""; });
        doc.AddParagraph(p => { p.Text = "FORMATION – DIPLOME"; p.Bold = true; });
        doc.AddParagraph(p => { p.Text = ""; });
        doc.AddParagraph(p => { p.Text = faker.Lorem.Sentence(); });
        doc.AddParagraph(p => { p.Text = faker.Lorem.Sentence(); });
        doc.AddParagraph(p => { p.Text = "LANGUES"; p.Bold = true; });
        doc.AddParagraph(p => { p.Text = faker.Lorem.Sentence(); });
        return (doc, name, email, title, years);
    }

    [Fact]
    public void Build_RendersNameSubtitleContactThenSectionedBullets()
    {
        var spec = SampleSpec();
        var doc = CvClassicTemplate.Build(spec);

        var paragraphs = Paragraphs(doc);
        Assert.Equal(spec.Name, paragraphs[0].FullText);
        Assert.True(paragraphs[0].Bold);
        Assert.Equal(WordAlignment.Center, paragraphs[0].Alignment);
        Assert.Equal(spec.Subtitle, paragraphs[1].FullText);
        Assert.Equal(1, paragraphs.Count(p => p.FullText.StartsWith("Email :")));
        Assert.Equal(3, doc.Elements.OfType<WordListItem>().Count());
        Assert.Equal(1, CountText(doc, "PROFIL"));
        Assert.Equal(1, CountText(doc, "PERMIS ET HABILITATIONS"));
    }

    [Fact]
    public void Build_SectionTitlesCarryTheSpecColor()
    {
        var doc = CvClassicTemplate.Build(SampleSpec());

        var title = Paragraphs(doc).First(p => p.FullText == "PROFIL");
        Assert.True(title.Bold);
        Assert.Equal("1F3B5F", title.Color?.Hex);
    }

    [Fact]
    public void Build_SerializedBulletsCarryListParagraphStyle()
    {
        using var ms = new MemoryStream();
        new OpenXmlDocxSerializer().Serialize(CvClassicTemplate.Build(SampleSpec()), ms);

        using var d = WordprocessingDocument.Open(new MemoryStream(ms.ToArray()), false);
        var docXml = new System.IO.StreamReader(d.MainDocumentPart!.GetStream()).ReadToEnd();
        Assert.Equal(3, docXml.Split("ListParagraph").Length - 1);
    }

    /// <summary>
    /// The spec's bullet geometry setter, with values of its own: 24 pt left and 12 pt
    /// hanging reach the serialised <c>w:ind</c> as 480/240 twips — proof the template
    /// passes the caller's numbers through instead of the fixed 18/18 default.
    /// </summary>
    [Fact]
    public void Build_SpecBulletIndent_ReachesTheSerializedGeometry()
    {
        var spec = SampleSpec();
        spec.BulletLeftIndent = 24;
        spec.BulletHangingIndent = 12;

        using var ms = new MemoryStream();
        new OpenXmlDocxSerializer().Serialize(CvClassicTemplate.Build(spec), ms);

        using var d = WordprocessingDocument.Open(new MemoryStream(ms.ToArray()), false);
        var inds = d.MainDocumentPart!.Document!.Body!
            .Descendants<Indentation>().ToList();

        Assert.Equal(3, inds.Count);
        foreach (var ind in inds)
        {
            Assert.Equal("480", ind.Left?.Value);
            Assert.Equal("240", ind.Hanging?.Value);
        }
    }

    [Fact]
    public void Extract_MapsNameContactSubtitleAndSectionedBullets()
    {
        var (source, name, email, title, years) = SyntheticSource();
        var spec = CvClassicTemplate.Extract(source);

        Assert.Equal(name, spec.Name);
        Assert.Equal($"Email : {email}", spec.Contact);
        Assert.Equal($"{title} – {years}", spec.Subtitle);
        Assert.Equal(2, spec.Sections.Count);
        Assert.Equal("FORMATION – DIPLOME", spec.Sections[0].Title);
        Assert.Equal(2, spec.Sections[0].Bullets.Count);
        Assert.Equal("LANGUES", spec.Sections[1].Title);
        Assert.Single(spec.Sections[1].Bullets);
    }

    /// <summary>
    /// The whole workflow a future CV runs: the original CV is the source of the facts,
    /// the job-targeted framing is authored into the extracted spec, and the result is
    /// saved — everything from create to save, asserted here rather than in a runner.
    /// </summary>
    [Fact]
    public void Workflow_ExtractAuthorBuildSave_RoundTripsTheWholeChain()
    {
        var sourcePath = Path.Combine(Path.GetTempPath(), $"cv-workflow-source-{Guid.NewGuid():N}.docx");
        var targetPath = Path.Combine(Path.GetTempPath(), $"cv-workflow-target-{Guid.NewGuid():N}.docx");
        try
        {
            var (source, name, _, _, _) = SyntheticSource();
            source.SaveAs(sourcePath);

            var spec = CvClassicTemplate.Extract(WordDocument.Load(sourcePath));
            spec.Sections.Insert(0, new CvSection("PROFIL",
            [
                "20 ans d'expérience en environnement d'entreprise exigeant.",
            ]));

            CvClassicTemplate.Build(spec).SaveAs(targetPath);

            var reloaded = WordDocument.Load(targetPath);
            var paragraphs = Paragraphs(reloaded);
            Assert.Equal(name, paragraphs[0].FullText);
            Assert.Equal("PROFIL", paragraphs[3].FullText);
            Assert.Equal("FORMATION – DIPLOME", paragraphs[4].FullText);
            Assert.Equal(4, reloaded.Elements.OfType<WordListItem>().Count());

            using var d = WordprocessingDocument.Open(targetPath, false);
            var docXml = new System.IO.StreamReader(d.MainDocumentPart!.GetStream()).ReadToEnd();
            Assert.Equal(4, docXml.Split("ListParagraph").Length - 1);
        }
        finally
        {
            File.Delete(sourcePath);
            File.Delete(targetPath);
        }
    }

    [Fact]
    public void BuildFrom_SourceToSave_RoundTripsThroughDisk()
    {
        var sourcePath = Path.Combine(Path.GetTempPath(), $"cv-source-{Guid.NewGuid():N}.docx");
        var targetPath = Path.Combine(Path.GetTempPath(), $"cv-target-{Guid.NewGuid():N}.docx");
        try
        {
            var (source, name, _, _, _) = SyntheticSource();
            source.SaveAs(sourcePath);

            CvClassicTemplate.BuildFrom(sourcePath).SaveAs(targetPath);

            using var d = WordprocessingDocument.Open(targetPath, false);
            var docXml = new System.IO.StreamReader(d.MainDocumentPart!.GetStream()).ReadToEnd();
            Assert.Equal(3, docXml.Split("ListParagraph").Length - 1);

            var reloaded = WordDocument.Load(targetPath);
            Assert.Equal(name, Paragraphs(reloaded)[0].FullText);
        }
        finally
        {
            File.Delete(sourcePath);
            File.Delete(targetPath);
        }
    }

    /// <summary>
    /// The worked example element by element: name, subtitle, contact, then each section's
    /// title and bullets in order — the chain <see cref="CvClassicTemplateTests"/> saves,
    /// asserted here instead.
    /// </summary>
    [Fact]
    public void ChauffeurNavetteCv_FullCreationEmitsEveryStepInOrder()
    {
        // One spec instance — the data is random per call, so expected and actual
        // must come from the same object or they would never agree.
        var spec = CvClassicTemplateTests.ChauffeurNavetteSpec();
        var doc = CvClassicTemplate.Build(spec);

        var expected = new List<(string Kind, string Text)>
        {
            ("P", spec.Name),
            ("P", spec.Subtitle),
            ("P", spec.Contact),
        };
        foreach (var section in spec.Sections)
        {
            expected.Add(("P", section.Title));
            foreach (var bullet in section.Bullets)
                expected.Add(("L", bullet));
        }

        var actual = doc.Elements
            .Select(e => e is WordParagraph p ? ("P", p.FullText) : ((string, string)?)(e as WordListItem is { } li ? ("L", li.Text) : null))
            .Where(t => t is not null)
            .Select(t => t!.Value)
            .ToList();

        Assert.Equal(expected, actual);
    }
}