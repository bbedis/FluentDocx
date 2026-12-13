using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;
using UglyToad.PdfPig;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// The public page-setup surface: the document-global statement and the per-section one.
/// Both are read back the two ways the library has — through a load, for the DOCX, and
/// through the page the PDF engine begins, for the engine — because a setup that only
/// lands in the model proves nothing about the page.
/// </summary>
public sealed class PageSetupTests : IDisposable
{
    private readonly string _root =
        Path.Combine(Path.GetTempPath(), "fluentdocx-pagesetup", Guid.NewGuid().ToString("N"));

    private readonly List<string> _created = new();

    public PageSetupTests() => Directory.CreateDirectory(_root);

    private string Tmp()
    {
        var path = Path.Combine(_root, Guid.NewGuid().ToString("N") + ".docx");
        _created.Add(path);
        return path;
    }

    private static byte[] Render(WordDocument doc)
    {
        using var stream = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(doc, stream);
        return stream.ToArray();
    }

    private static byte[] ExportPdf(WordDocument doc)
    {
        using var stream = new MemoryStream();
        EngineOptions.Default.Pdf().Export(doc, stream);
        return stream.ToArray();
    }

    public void Dispose()
    {
        foreach (var path in _created)
        {
            try
            {
                if (File.Exists(path))
                    File.Delete(path);
            }
            catch (IOException)
            {
                // A temp file the OS holds: leaving it behind is the lesser failure.
            }
        }

        try
        {
            Directory.Delete(_root, recursive: true);
        }
        catch (IOException)
        {
            // Same — the directory is temp by construction.
        }
    }

    [Fact]
    public void PageSetup_states_every_side_of_the_document_global_setup()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("One.");

        doc.PageSetup(p => p
            .Landscape()
            .PageSize(700, 500)
            .Margins(72, 36, 90, 90)
            .HeaderDistance(20)
            .FooterDistance(30));

        Assert.Equal(WordPageOrientation.Landscape, doc.Model.PageOrientation);
        Assert.Equal(700, doc.Model.PageWidthPt);
        Assert.Equal(500, doc.Model.PageHeightPt);
        Assert.Equal(72, doc.Model.MarginTopPt);
        Assert.Equal(36, doc.Model.MarginBottomPt);
        Assert.Equal(90, doc.Model.MarginLeftPt);
        Assert.Equal(90, doc.Model.MarginRightPt);
        Assert.Equal(20, doc.Model.HeaderDistancePt);
        Assert.Equal(30, doc.Model.FooterDistancePt);
    }

    [Fact]
    public void PageSetup_replaces_a_side_it_states_and_leaves_the_rest()
    {
        var doc = WordDocument.Create();
        doc.Model.MarginTopPt = 100;
        doc.Model.HeaderDistancePt = 44;

        doc.PageSetup(p => p.Margins(36, 36, 36, 36));

        Assert.Equal(36, doc.Model.MarginTopPt);
        Assert.Equal(44, doc.Model.HeaderDistancePt);
    }

    [Fact]
    public void An_unstated_orientation_does_not_turn_a_stated_size()
    {
        // The model's own orientation defaults to portrait; a setup that states no
        // orientation must not read that default as a statement and turn the page.
        var doc = WordDocument.Create();
        doc.Model.PageWidthPt = 792;
        doc.Model.PageHeightPt = 612;

        doc.PageSetup(p => p.Margins(36, 36, 36, 36));

        Assert.Equal(792, doc.Model.PageWidthPt);
        Assert.Equal(612, doc.Model.PageHeightPt);
        Assert.Equal(WordPageOrientation.Portrait, doc.Model.PageOrientation);
    }

    [Fact]
    public void An_stated_orientation_turns_a_stated_size()
    {
        var doc = WordDocument.Create();
        doc.Model.PageWidthPt = 595;
        doc.Model.PageHeightPt = 842;

        doc.PageSetup(p => p.Landscape());

        Assert.Equal(842, doc.Model.PageWidthPt);
        Assert.Equal(595, doc.Model.PageHeightPt);
        Assert.Equal(WordPageOrientation.Landscape, doc.Model.PageOrientation);
    }

    [Fact]
    public void The_document_global_setup_round_trips()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("One.");
        doc.PageSetup(p => p.Landscape().Margins(72, 36, 90, 90));

        var path = Tmp();
        doc.SaveAs(path);

        using var loaded = WordDocument.Load(path);

        // The orientation comes back as the size it wrote — a load reads w:pgSz, not
        // w:pgSz/@w:orient — so 792x612 is the landscape statement read back.
        Assert.Equal(792, loaded.Model.PageWidthPt);
        Assert.Equal(612, loaded.Model.PageHeightPt);
        Assert.Equal(72, loaded.Model.MarginTopPt);
        Assert.Equal(36, loaded.Model.MarginBottomPt);
        Assert.Equal(90, loaded.Model.MarginLeftPt);
        Assert.Equal(90, loaded.Model.MarginRightPt);
    }

    [Fact]
    public void AddSection_states_the_setup_of_the_section_it_ends()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("One.");
        doc.AddSection(s => s.Portrait());
        doc.AddParagraph("Two.");
        doc.AddSection(s => s.Landscape().Margins(50, 60, 70, 80).HeaderDistance(20));
        doc.AddParagraph("Three.");

        var sections = doc.Model.Elements.OfType<WordSection>().ToList();

        Assert.Equal(2, sections.Count);
        Assert.Equal(WordPageOrientation.Portrait, sections[0].Orientation);
        Assert.Null(sections[0].MarginTopPt);
        Assert.Equal(WordPageOrientation.Landscape, sections[1].Orientation);
        Assert.Equal(50, sections[1].MarginTopPt);
        Assert.Equal(60, sections[1].MarginBottomPt);
        Assert.Equal(70, sections[1].MarginLeftPt);
        Assert.Equal(80, sections[1].MarginRightPt);
        Assert.Equal(20, sections[1].HeaderDistancePt);
        Assert.Null(sections[1].FooterDistancePt);
    }

    [Fact]
    public void A_section_keeps_answering_to_the_document_for_what_it_does_not_state()
    {
        var doc = WordDocument.Create();
        doc.PageSetup(p => p.Margins(72, 72, 90, 90));
        doc.AddParagraph("One.");
        doc.AddSection(s => s.Landscape());
        doc.AddParagraph("Two.");

        var section = doc.Model.Elements.OfType<WordSection>().Single();

        Assert.Null(section.MarginTopPt);
        Assert.Null(section.PageWidthPt);
        Assert.Equal(WordPageOrientation.Landscape, section.Orientation);
    }

    [Fact]
    public void An_oriented_section_turns_an_inherited_size_and_leaves_the_document()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("One.");
        doc.AddSection(s => s.Landscape());
        doc.AddParagraph("Two.");
        doc.PageSetup(p => p.PageSize(595, 842));

        var path = Tmp();
        doc.SaveAs(path);

        using var loaded = WordDocument.Load(path);
        var section = loaded.Model.Elements.OfType<WordSection>().Single();

        Assert.True(section.PageWidthPt > section.PageHeightPt, "the landscape section kept a portrait size.");
        Assert.True(
            loaded.Model.PageWidthPt < loaded.Model.PageHeightPt,
            "the document turned with the section it did not ask to turn.");
    }

    [Fact]
    public void The_writer_states_the_orient_attribute_for_an_oriented_section()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("One.");
        doc.AddSection(s => s.Landscape());

        using var stream = new MemoryStream(Render(doc));
        using var package = WordprocessingDocument.Open(stream, false);
        var body = package.MainDocumentPart!.Document!.Body!;
        var pageSize = body
            .Descendants<SectionProperties>()
            .First()
            .GetFirstChild<PageSize>()!;

        Assert.Equal(PageOrientationValues.Landscape, pageSize.Orient?.Value);
        Assert.True(pageSize.Width!.Value > pageSize.Height!.Value);
    }

    [Fact]
    public void A_section_stating_landscape_renders_its_page_landscape()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("One.");
        doc.AddSection(s => s.Landscape());
        doc.AddParagraph("Two.");

        using var pdf = PdfDocument.Open(new MemoryStream(ExportPdf(doc)));

        Assert.Equal(2, pdf.NumberOfPages);
        Assert.True(pdf.GetPage(1).Width > pdf.GetPage(1).Height, "page 1 is not landscape.");
        Assert.True(pdf.GetPage(2).Width < pdf.GetPage(2).Height, "page 2 is not portrait.");
    }

    [Fact]
    public void The_engine_turns_an_inherited_size_for_an_oriented_section()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("One.");
        doc.AddSection(s => s.Landscape());
        doc.AddParagraph("Two.");
        doc.PageSetup(p => p.PageSize(595, 842));

        using var pdf = PdfDocument.Open(new MemoryStream(ExportPdf(doc)));

        Assert.True(pdf.GetPage(1).Width > pdf.GetPage(1).Height, "page 1 is not landscape.");
        Assert.True(pdf.GetPage(2).Width < pdf.GetPage(2).Height, "page 2 is not portrait.");
    }

    [Fact]
    public void PageSetup_returns_this_IsChainable()
    {
        var doc = WordDocument.Create();

        Assert.Same(doc, doc.PageSetup(_ => { }));
        Assert.Same(doc, doc.AddSection(_ => { }));
    }

    [Fact]
    public void PageSetup_rejects_a_null_configure()
        => Assert.Throws<ArgumentNullException>(() => WordDocument.Create().PageSetup(null!));

    [Fact]
    public void AddSection_rejects_a_null_configure()
        => Assert.Throws<ArgumentNullException>(() => WordDocument.Create().AddSection(null!));

    [Theory]
    [InlineData(0, 100)]
    [InlineData(-1, 100)]
    [InlineData(100, 0)]
    [InlineData(100, -1)]
    public void PageSize_rejects_a_side_that_is_not_positive(double widthPt, double heightPt)
        => Assert.Throws<ArgumentOutOfRangeException>(
            () => new PageSetup().PageSize(widthPt, heightPt));

    [Fact]
    public void Margins_reject_a_negative_side()
        => Assert.Throws<ArgumentOutOfRangeException>(
            () => new PageSetup().Margins(0, -1, 0, 0));

    [Fact]
    public void The_chrome_distances_reject_a_negative_distance()
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => new PageSetup().HeaderDistance(-1));
        Assert.Throws<ArgumentOutOfRangeException>(() => new PageSetup().FooterDistance(-1));
    }

    [Fact]
    public void PageSetup_by_index_states_the_section_it_names()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("One.");
        doc.AddSection();
        doc.AddParagraph("Two.");
        doc.AddSection();
        doc.AddParagraph("Three.");

        var returned = doc.PageSetup(1, p => p.Landscape().Margins(50, 60, 70, 80));

        Assert.Same(doc, returned);
        var sections = doc.Model.Elements.OfType<WordSection>().ToList();
        Assert.Equal(WordPageOrientation.Landscape, sections[1].Orientation);
        Assert.Equal(50, sections[1].MarginTopPt);
        Assert.Equal(80, sections[1].MarginRightPt);
        Assert.Null(sections[0].Orientation);
        Assert.Equal(WordPageOrientation.Portrait, doc.Model.PageOrientation);
    }

    [Fact]
    public void The_last_section_index_states_the_document_global_setup()
    {
        // One break, two sections: index 1 is the last, and it carries no break — it is
        // the document-global statement, the same ground PageSetup(p => …) states.
        var doc = WordDocument.Create();
        doc.AddParagraph("One.");
        doc.AddSection();
        doc.AddParagraph("Two.");

        doc.PageSetup(1, p => p.Landscape());

        Assert.Equal(WordPageOrientation.Landscape, doc.Model.PageOrientation);
    }

    [Fact]
    public void A_loaded_sections_setup_can_be_re_stated()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("One.");
        doc.AddSection();
        doc.AddParagraph("Two.");
        doc.AddSection();
        doc.AddParagraph("Three.");

        var path = Tmp();
        doc.SaveAs(path);

        using var loaded = WordDocument.Load(path);
        loaded.PageSetup(1, p => p.Landscape());

        var second = Tmp();
        loaded.SaveAs(second);

        using var reopened = WordDocument.Load(second);
        var sections = reopened.Model.Elements.OfType<WordSection>().ToList();

        Assert.Equal(2, sections.Count);
        Assert.True(
            sections[0].PageWidthPt < sections[0].PageHeightPt,
            "the section before the one that was restated moved with it.");
        Assert.True(sections[1].PageWidthPt > sections[1].PageHeightPt, "the restated section is not landscape.");
        Assert.True(
            reopened.Model.PageWidthPt < reopened.Model.PageHeightPt,
            "the last section moved with the one that was restated.");
    }

    [Fact]
    public void A_re_stated_section_renders_landscape_and_the_rest_do_not()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("One.");
        doc.AddSection();
        doc.AddParagraph("Two.");
        doc.AddSection();
        doc.AddParagraph("Three.");

        doc.PageSetup(1, p => p.Landscape());

        using var pdf = PdfDocument.Open(new MemoryStream(ExportPdf(doc)));

        Assert.Equal(3, pdf.NumberOfPages);
        Assert.True(pdf.GetPage(1).Width < pdf.GetPage(1).Height, "page 1 is not portrait.");
        Assert.True(pdf.GetPage(2).Width > pdf.GetPage(2).Height, "page 2 is not landscape.");
        Assert.True(pdf.GetPage(3).Width < pdf.GetPage(3).Height, "page 3 is not portrait.");
    }

    [Theory]
    [InlineData(2)]
    [InlineData(99)]
    public void A_section_index_past_the_last_is_rejected(int sectionIndex)
    {
        // One break, two sections — 0 and 1. Both are stated; 2 is past the last.
        var doc = WordDocument.Create();
        doc.AddParagraph("One.");
        doc.AddSection();

        Assert.Throws<ArgumentOutOfRangeException>(
            () => doc.PageSetup(sectionIndex, _ => { }));
    }

    [Fact]
    public void A_negative_section_index_is_rejected()
        => Assert.Throws<ArgumentOutOfRangeException>(
            () => WordDocument.Create().PageSetup(-1, _ => { }));

    [Fact]
    public void PageSetup_by_index_rejects_a_null_configure()
        => Assert.Throws<ArgumentNullException>(
            () => WordDocument.Create().PageSetup(0, null!));

    [Fact]
    public void Landscape_turns_a_size_the_document_already_states()
    {
        var doc = WordDocument.Create();
        doc.Model.PageWidthPt = 595;
        doc.Model.PageHeightPt = 842;

        doc.Landscape();

        Assert.Equal(842, doc.Model.PageWidthPt);
        Assert.Equal(595, doc.Model.PageHeightPt);
        Assert.Equal(WordPageOrientation.Landscape, doc.Model.PageOrientation);
    }

    [Fact]
    public void Portrait_turns_a_size_the_document_already_states()
    {
        var doc = WordDocument.Create();
        doc.Model.PageWidthPt = 792;
        doc.Model.PageHeightPt = 612;

        doc.Portrait();

        Assert.Equal(612, doc.Model.PageWidthPt);
        Assert.Equal(792, doc.Model.PageHeightPt);
        Assert.Equal(WordPageOrientation.Portrait, doc.Model.PageOrientation);
    }

    [Fact]
    public void The_loader_reads_the_orient_attribute()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("One.");
        doc.AddSection();
        doc.AddParagraph("Two.");
        doc.Landscape();

        var path = Tmp();
        doc.SaveAs(path);

        using var loaded = WordDocument.Load(path);

        Assert.Equal(WordPageOrientation.Landscape, loaded.Model.PageOrientation);
        Assert.Equal(
            WordPageOrientation.Landscape,
            loaded.Model.Elements.OfType<WordSection>().Single().Orientation);
    }

    [Fact]
    public void A_stated_orient_is_read_even_when_the_size_disagrees()
    {
        // Hand-set: a page whose width and height say portrait and whose w:orient says
        // landscape. The loader reads the statement, not the implication — and a re-save
        // hands the source's own page back rather than rewriting it.
        var doc = WordDocument.Create();
        doc.AddParagraph("One.");
        doc.Model.PageWidthPt = 612;
        doc.Model.PageHeightPt = 792;
        doc.Model.PageOrientation = WordPageOrientation.Landscape;

        var path = Tmp();
        doc.SaveAs(path);

        using var loaded = WordDocument.Load(path);

        Assert.Equal(WordPageOrientation.Landscape, loaded.Model.PageOrientation);
        Assert.Equal(612, loaded.Model.PageWidthPt);
        Assert.Equal(792, loaded.Model.PageHeightPt);
    }
}