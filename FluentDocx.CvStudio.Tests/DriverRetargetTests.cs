using FluentDocx.CvStudio;
using FluentDocx.Model;
using UglyToad.PdfPig;

namespace FluentDocx.CvStudio.Tests;

/// <summary>
/// The retarget chain on the real source: the software-engineer CV is loaded, its facts
/// extracted into a spec, the job-targeted framing re-authored for the shuttle-driver
/// post, and the result saved as a <c>.docx</c> and exported as a <c>.pdf</c>. Every hop
/// is read back — the spec from the source, the document from the disk, the text from
/// the PDF with the plan's validation dep — so nothing in the chain is assumed.
/// </summary>
public sealed class DriverRetargetTests
{
    private const string SourceAsset = "BADIS_Bacem_CV_2025-2.docx";

    private static string SourcePath
    {
        get
        {
            var path = Path.Combine(AppContext.BaseDirectory, "Assets", SourceAsset);
            Assert.True(File.Exists(path), $"Source CV missing from test output: {path}");
            return path;
        }
    }

    /// <summary>
    /// Where the retargeted pair lands so a human can open it: <c>samples-output/</c> at
    /// the repo root, found by walking up from the test binary; temp when undiscoverable.
    /// </summary>
    private static string OutputDir
    {
        get
        {
            var dir = new DirectoryInfo(AppContext.BaseDirectory);
            while (dir is not null && !File.Exists(Path.Combine(dir.FullName, "FluentDocx.slnx")))
                dir = dir.Parent;
            var outDir = Path.Combine(dir?.FullName ?? Path.GetTempPath(), "samples-output");
            Directory.CreateDirectory(outDir);
            return outDir;
        }
    }

    /// <summary>
    /// The source's French text carries typographic apostrophes (U+2019); the asserts
    /// quote with the straight one, so both sides pass through here before comparing.
    /// </summary>
    private static string Norm(string text) => text.Replace('’', '\'');

    /// <summary>
    /// The half the retarget stands on: the source states its facts in the shape the
    /// classic template reads — name, contact, the bold title lines, the capitals headers
    /// and the lines under them.
    /// </summary>
    [Fact]
    public void Extract_ReadsTheFactsTheSourceStates()
    {
        var spec = CvClassicTemplate.Extract(WordDocument.Load(SourcePath));

        Assert.Equal("BADIS Bacem", spec.Name);
        Assert.Contains("@", spec.Contact);
        Assert.Contains("20 ans d'expérience", Norm(spec.Subtitle));
        Assert.Contains(spec.Sections, section => section.Title == "FORMATION – DIPLOME");
        Assert.Contains(spec.Sections, section => section.Title == "LANGUES");
    }

    /// <summary>
    /// The whole deal in one test: load, extract, re-author the framing for the driver
    /// post over the extracted facts, save the <c>.docx</c>, export the <c>.pdf</c>, and
    /// read both back. The formation and language bullets in the built document are the
    /// source's own — proof the rewrite carried the facts instead of inventing them.
    /// </summary>
    [Fact]
    public void The_retarget_chain_saves_a_driver_docx_and_exports_its_pdf()
    {
        var source = CvClassicTemplate.Extract(WordDocument.Load(SourcePath));

        // The framing is authored for the driver post; the facts come from the source.
        var formation = source.Sections.FirstOrDefault(s => s.Title == "FORMATION – DIPLOME");
        var langues = source.Sections.FirstOrDefault(s => s.Title == "LANGUES");

        var spec = new CvClassicSpec
        {
            Name = source.Name,
            Subtitle = "Candidature : Conducteur de navette entreprise",
            Contact = source.Contact,
            // The spec states no spacing of its own — without this the sections would
            // sit flush against the text above them in both the .docx and the .pdf.
            SectionSpacingBefore = 15,
            Sections =
            {
                new CvSection("PROFIL",
                [
                    "20 ans d'expérience professionnelle en environnement d'entreprise exigeant.",
                    "Reconversion assumée vers la conduite de navette entreprise : rigueur, sécurité et ponctualité.",
                ]),
                new CvSection("EXPÉRIENCE PROFESSIONNELLE — 20 ANS",
                [
                    "Ingénieur Développeur Senior – BNP Paribas (CIB) | Juillet 2023 – Octobre 2025.",
                    "Ingénieur Développeur Senior – Edenred | Novembre 2022 – Juin 2023.",
                    "Ingénieur Développeur Confirmé – Aréas Assurance | Avril 2019 – Août 2020.",
                ]),
                new CvSection("FORMATION", formation?.Bullets ?? []),
                new CvSection("LANGUES", langues?.Bullets ?? []),
            },
        };

        // The carried facts are really carried: the source's own bullets reached the spec.
        Assert.NotEmpty(spec.Sections[2].Bullets);
        Assert.NotEmpty(spec.Sections[3].Bullets);

        var docxPath = Path.Combine(OutputDir, "BADIS_Bacem_CV_conducteur_navette.docx");
        var pdfPath = Path.Combine(OutputDir, "BADIS_Bacem_CV_conducteur_navette.pdf");

        using (var built = CvClassicTemplate.Build(spec))
        {
            built.SaveAs(docxPath);
            built.SavePdf(pdfPath);
        }

        Assert.True(File.Exists(docxPath));
        Assert.True(File.Exists(pdfPath));

        using var reloaded = WordDocument.Load(docxPath);
        var paragraphs = reloaded.Elements.OfType<WordParagraph>().ToList();
        Assert.Equal(spec.Name, paragraphs[0].FullText);
        Assert.Contains(spec.Subtitle, paragraphs.Select(p => p.FullText));
        Assert.Contains(spec.Contact, paragraphs.Select(p => p.FullText));

        // The carried formation bullet landed as a list item, not a paragraph — the
        // whole line is the item, so the check is a predicate over the items, not an
        // element match on a fragment.
        var itemText = reloaded.Elements.OfType<WordListItem>().Select(li => li.Text).ToList();
        Assert.Contains(itemText, text => Norm(text).Contains("Diplôme d'ingénieur"));
        Assert.NotEmpty(itemText);

        using var pdf = PdfDocument.Open(pdfPath);
        var text = string.Join("\n", pdf.GetPages().Select(p => p.Text));
        Assert.Contains("BADIS Bacem", text);
        Assert.Contains('•', text);
    }
}