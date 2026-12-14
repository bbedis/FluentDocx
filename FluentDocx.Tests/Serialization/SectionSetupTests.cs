using FluentDocx.Model;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// The per-section setup round-trips: a document whose sections state their own
/// geometry, chrome distances and chrome comes back from a load with every side the
/// break stated — the shape Word's own <c>w:sectPr</c> carries, read from the
/// section-start ones as well as the body-level one.
/// </summary>
public sealed class SectionSetupTests : IDisposable
{
    private readonly string _root =
        Path.Combine(Path.GetTempPath(), "fluentdocx-sections", Guid.NewGuid().ToString("N"));

    private readonly List<string> _created = new();

    public SectionSetupTests() => Directory.CreateDirectory(_root);

    private string Tmp()
    {
        var path = Path.Combine(_root, Guid.NewGuid().ToString("N") + ".docx");
        _created.Add(path);
        return path;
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
    public void A_loaded_document_carries_each_sections_setup()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("One.");
        doc.AddSection();
        doc.AddParagraph("Two.");

        var section = doc.Model.Elements.OfType<WordSection>().Single();
        section.PageWidthPt = 612;
        section.PageHeightPt = 792;
        section.MarginTopPt = 100;
        section.HeaderDistancePt = 40;
        section.FooterDistancePt = 50;
        section.HeaderContent = new WordPageContent(
            PageContentAlignment.Center,
            [new WordTextItem("Sec head"), new WordFieldItem(WordFieldKind.Page)]);
        section.FooterContent = new WordPageContent(
            PageContentAlignment.Right,
            [new WordFieldItem(WordFieldKind.NumPages)]);

        var path = Tmp();
        doc.SaveAs(path);

        using var loaded = WordDocument.Load(path);
        var reloaded = loaded.Model.Elements.OfType<WordSection>().Single();

        Assert.Equal(612, reloaded.PageWidthPt);
        Assert.Equal(792, reloaded.PageHeightPt);
        Assert.Equal(100, reloaded.MarginTopPt);
        Assert.Equal(40, reloaded.HeaderDistancePt);
        Assert.Equal(50, reloaded.FooterDistancePt);

        Assert.NotNull(reloaded.HeaderContent);
        Assert.Equal(PageContentAlignment.Center, reloaded.HeaderContent!.Alignment);
        Assert.Equal(2, reloaded.HeaderContent.Items.Count);
        Assert.Equal("Sec head", Assert.IsType<WordTextItem>(reloaded.HeaderContent.Items[0]).Text);
        Assert.Equal(WordFieldKind.Page, Assert.IsType<WordFieldItem>(reloaded.HeaderContent.Items[1]).Kind);

        Assert.NotNull(reloaded.FooterContent);
        Assert.Equal(PageContentAlignment.Right, reloaded.FooterContent!.Alignment);
        Assert.Equal(
            WordFieldKind.NumPages,
            Assert.IsType<WordFieldItem>(reloaded.FooterContent.Items[0]).Kind);
    }

    [Fact]
    public void The_document_global_chrome_distances_read_back()
    {
        // The body-level sectPr carries the chrome distances the model states; a load
        // reads them into the document-global statement, the way it reads the margins.
        var doc = WordDocument.Create();
        doc.AddParagraph("One.");
        doc.Model.HeaderDistancePt = 44;
        doc.Model.FooterDistancePt = 55;

        var path = Tmp();
        doc.SaveAs(path);

        using var loaded = WordDocument.Load(path);

        Assert.Equal(44, loaded.Model.HeaderDistancePt);
        Assert.Equal(55, loaded.Model.FooterDistancePt);
    }

    [Fact]
    public void A_section_break_reads_back_as_one_element_not_two()
    {
        // The writer puts a section break on an empty paragraph carrying a w:sectPr.
        // The loader must not read that paragraph back as both a WordParagraph and a
        // WordSection — the section break is one element, not two.
        var doc = WordDocument.Create();
        doc.AddParagraph("One.");
        doc.AddSection();
        doc.AddParagraph("Two.");

        var path = Tmp();
        doc.SaveAs(path);

        using var loaded = WordDocument.Load(path);
        var elements = loaded.Model.Elements.ToList();

        // Three elements: paragraph, section break, paragraph. Not four.
        Assert.Equal(3, elements.Count);
        Assert.IsType<WordParagraph>(elements[0]);
        Assert.IsType<WordSection>(elements[1]);
        Assert.IsType<WordParagraph>(elements[2]);
    }
}