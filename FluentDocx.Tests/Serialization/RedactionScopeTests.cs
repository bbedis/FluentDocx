using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// Redaction must reach every piece of visible text in a document — table cells
/// (nested tables included), headers and footers (document-global and per section),
/// notes, comments, content controls, revisions, hyperlink labels, the watermark,
/// and every run of a paragraph or bullet — not just top-level paragraphs.
/// </summary>
public class RedactionScopeTests : IDisposable
{
    private readonly string _root =
        Path.Combine(Path.GetTempPath(), "fluentdocx-redaction", Guid.NewGuid().ToString("N"));

    public RedactionScopeTests() => Directory.CreateDirectory(_root);

    public void Dispose()
    {
        try
        {
            if (Directory.Exists(_root))
                Directory.Delete(_root, recursive: true);
        }
        catch (IOException)
        {
            // Best-effort cleanup in tests.
        }
    }

    private static WordDocument DocWithSecretInTable() =>
        WordDocument.Create().AddTable(t => t.AddRow("public text", "SECRET"));

    [Fact]
    public void Redact_TableCellText_Cleared()
    {
        var doc = DocWithSecretInTable();

        doc.Redact(s => s.Contains("SECRET"));

        var table = doc.Elements.OfType<WordTable>().Single();
        Assert.Equal("public text", table.Rows[0].Cells[0].Text);
        Assert.Equal(string.Empty, table.Rows[0].Cells[1].Text);
    }

    [Fact]
    public void Redact_NestedTableCell_Cleared()
    {
        var inner = WordDocument.Create().AddTable(t => t.AddRow("NESTED SECRET"));
        var innerTable = inner.Elements.OfType<WordTable>().Single();

        var doc = WordDocument.Create().AddTable(t => t.AddRow("outer"));
        var outerTable = doc.Elements.OfType<WordTable>().Single();
        outerTable.Rows[0].Cells[0].Elements.Add(innerTable);

        doc.Redact(s => s.Contains("SECRET"));

        Assert.Equal(string.Empty, innerTable.Rows[0].Cells[0].Text);
    }

    [Fact]
    public void Redact_MultiRunParagraph_EveryRunCleared()
    {
        var doc = WordDocument.Create()
            .AddParagraph(r => r.Text("Hello ").Bold().Text("SECRET").Text(" world"));

        doc.Redact(s => s.Contains("SECRET"));

        var para = doc.Elements.OfType<WordParagraph>().Single();
        Assert.Equal(string.Empty, para.FullText);
        Assert.All(para.Runs, run => Assert.Equal(string.Empty, run.Text));
    }

    [Fact]
    public void Redact_MultiRunParagraph_RegexKeepsNonMatchingRunsText()
    {
        var doc = WordDocument.Create()
            .AddParagraph(r => r.Text("keep ").Text("1234").Text(" tail"));

        new RegexRedactor(@"\d+").Redact(doc, _ => true);

        var para = doc.Elements.OfType<WordParagraph>().Single();
        // Only the digits go; the rest of the text stays, on the first run.
        Assert.Equal("keep  tail", para.FullText);
    }

    [Fact]
    public void Redact_Bullet_Cleared()
    {
        var doc = WordDocument.Create().AddBullet("bullet SECRET");

        doc.Redact(s => s.Contains("SECRET"));

        var item = doc.Elements.OfType<WordListItem>().Single();
        Assert.Equal(string.Empty, item.FullText);
    }

    [Fact]
    public void Redact_RunBackedBullet_TextGoneFromTheWrittenFile()
    {
        // The serializer writes an item's runs when it has any and its Text only when it has
        // none, so a bullet imported with runs kept its secret in the written document until
        // the runs were redacted too.
        var path = Path.Combine(_root, Guid.NewGuid().ToString("N") + ".docx");
        var doc = WordDocument.FromMarkdown("- bullet SECRET\n");

        doc.Redact(s => s.Contains("SECRET"));
        doc.SaveAs(path);

        var reloaded = WordDocument.Load(path);
        Assert.Equal(string.Empty, reloaded.Elements.OfType<WordListItem>().Single().FullText);
    }

    [Fact]
    public void Redact_HeaderAndFooter_Cleared()
    {
        var doc = WordDocument.Create()
            .AddParagraph("body")
            .Header(h => h.Text("HEADER SECRET"))
            .Footer(f => f.Text("FOOTER SECRET"));

        doc.Redact(s => s.Contains("SECRET"));

        var header = doc.Model.HeaderContent;
        var footer = doc.Model.FooterContent;
        Assert.NotNull(header);
        Assert.NotNull(footer);
        Assert.All(header.Items.OfType<WordTextItem>(), item => Assert.Equal(string.Empty, item.Text));
        Assert.All(footer.Items.OfType<WordTextItem>(), item => Assert.Equal(string.Empty, item.Text));
    }

    [Fact]
    public void Redact_PerSectionHeader_Cleared()
    {
        var section = new WordSection
        {
            HeaderContent = new WordPageContent(
                PageContentAlignment.Left,
                new WordPageContentItem[] { new WordTextItem("section SECRET") }),
        };
        var doc = WordDocument.Create();
        doc.AddElements(new WordElement[] { section });

        doc.Redact(s => s.Contains("SECRET"));

        Assert.All(section.HeaderContent!.Items.OfType<WordTextItem>(),
            item => Assert.Equal(string.Empty, item.Text));
    }

    [Fact]
    public void Redact_NotesAndComment_Cleared()
    {
        var doc = WordDocument.Create()
            .AddParagraph("body")
            .AddFootnote("footnote SECRET")
            .AddEndnote("endnote SECRET")
            .AddComment("comment SECRET");

        doc.Redact(s => s.Contains("SECRET"));

        var footnote = doc.Elements.OfType<WordFootnote>().Single();
        var endnote = doc.Elements.OfType<WordEndnote>().Single();
        var comment = doc.Elements.OfType<WordComment>().Single();
        Assert.Equal(string.Empty, footnote.Text);
        Assert.Equal(string.Empty, endnote.Text);
        Assert.Equal(string.Empty, comment.Text);
    }

    [Fact]
    public void Redact_HyperlinkLabel_Cleared()
    {
        var doc = WordDocument.Create()
            .AddParagraph("body")
            .AddHyperlink("SECRET link", "https://example.com");

        doc.Redact(s => s.Contains("SECRET"));

        var hyperlink = doc.Elements.OfType<WordHyperlink>().Single();
        Assert.Equal(string.Empty, hyperlink.Text);
        // The URL is not text — it stays.
        Assert.Equal("https://example.com", hyperlink.Url);
    }

    [Fact]
    public void Redact_ContentControlAndRevision_Cleared()
    {
        var control = new WordContentControl("tag", "alias", "control SECRET");
        var revision = new WordRevision(WordRevisionKind.Insertion, "revision SECRET");
        var doc = WordDocument.Create().AddParagraph("body");
        doc.AddElements(new WordElement[] { control, revision });

        doc.Redact(s => s.Contains("SECRET"));

        Assert.Equal(string.Empty, control.Text);
        Assert.Equal(string.Empty, revision.Text);
    }

    [Fact]
    public void Redact_Watermark_Cleared()
    {
        var doc = WordDocument.Create().AddParagraph("body").SetWatermark("SECRET DRAFT");

        doc.Redact(s => s.Contains("SECRET"));

        Assert.Equal(string.Empty, doc.Model.Watermark!.Text);
    }

    [Fact]
    public void Redact_SaveAndReload_TableTextGone()
    {
        var path = Path.Combine(_root, Guid.NewGuid().ToString("N") + ".docx");
        var doc = DocWithSecretInTable();

        doc.Redact(s => s.Contains("SECRET"));
        doc.SaveAs(path);

        var reloaded = WordDocument.Load(path);
        var table = reloaded.Elements.OfType<WordTable>().Single();
        Assert.Equal("public text", table.Rows[0].Cells[0].Text);
        Assert.Equal(string.Empty, table.Rows[0].Cells[1].Text);
    }
}