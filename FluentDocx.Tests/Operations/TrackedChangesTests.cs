using Bogus;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Operations;

/// <summary>
/// Covers <see cref="TrackedChanges"/> and the <see cref="WordRevision"/> element —
/// <c>w:ins</c> / <c>w:del</c>, and resolving them.
/// </summary>
public class TrackedChangesTests
{
    private static byte[] Render(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(doc, ms);
        return ms.ToArray();
    }

    private static byte[] ExportPdf(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Pdf().Export(doc, ms);
        return ms.ToArray();
    }

    private static string Validate(WordDocument doc)
    {
        using var word = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        return string.Join(
            Environment.NewLine,
            new OpenXmlValidator().Validate(word.MainDocumentPart!).Select(e => e.Description));
    }

    #region Emission

    [Fact]
    public void Insertion_EmitsWInsWrappingARun()
    {
        var doc = WordDocument.Create();
        var author = new Faker().Name.FullName();
        doc.AddElements([new WordRevision(WordRevisionKind.Insertion, "added")
            { Author = author, Date = new DateTime(2026, 12, 1, 0, 0, 0, DateTimeKind.Utc) }]);

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var body = d.MainDocumentPart!.Document!.Body!;

        var ins = Assert.Single(body.Descendants<InsertedRun>());
        Assert.Equal(author, ins.Author!.Value);
        Assert.Equal("added", ins.Descendants<Text>().Single().Text);
        Assert.Empty(body.Descendants<DeletedRun>());
    }

    [Fact]
    public void Deletion_EmitsWDelWrappingDelText()
    {
        var doc = WordDocument.Create();
        doc.AddElements([new WordRevision(WordRevisionKind.Deletion, "removed")]);

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var body = d.MainDocumentPart!.Document!.Body!;

        var del = Assert.Single(body.Descendants<DeletedRun>());

        // A deletion's text is w:delText, not w:t — Word reads the two differently.
        Assert.Equal("removed", del.Descendants<DeletedText>().Single().Text);
        Assert.Empty(del.Descendants<Text>());
    }

    [Fact]
    public void Revisions_GetSequentialIds_WhenNoneAreGiven()
    {
        var doc = WordDocument.Create();
        doc.AddElements(
        [
            new WordRevision(WordRevisionKind.Insertion, "one"),
            new WordRevision(WordRevisionKind.Deletion, "two"),
        ]);

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var body = d.MainDocumentPart!.Document!.Body!;

        var ids = body.Descendants<InsertedRun>().Select(c => c.Id!.Value)
            .Concat(body.Descendants<DeletedRun>().Select(c => c.Id!.Value))
            .ToList();

        Assert.Equal(2, ids.Count);
        Assert.Equal(ids.Count, ids.Distinct().Count());
    }

    [Fact]
    public void Revision_ExplicitId_IsUsed()
    {
        var doc = WordDocument.Create();
        doc.AddElements([new WordRevision(WordRevisionKind.Insertion, "x") { RevisionId = 42 }]);

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var body = d.MainDocumentPart!.Document!.Body!;

        Assert.Equal("42", body.Descendants<InsertedRun>().Single().Id!.Value);
    }

    [Fact]
    public void Revision_IsSchemaValid()
    {
        var doc = WordDocument.Create().AddParagraph("before");
        doc.AddElements(
        [
            new WordRevision(WordRevisionKind.Insertion, "in") { Author = "A" },
            new WordRevision(WordRevisionKind.Deletion, "out") { Author = "A" },
        ]);
        doc.AddParagraph("after");

        Assert.Empty(Validate(doc));
    }

    [Fact]
    public void Revision_RendersToPdf()
    {
        var doc = WordDocument.Create();
        doc.AddElements(
        [
            new WordRevision(WordRevisionKind.Insertion, "in"),
            new WordRevision(WordRevisionKind.Deletion, "out"),
        ]);

        var bytes = ExportPdf(doc);
        Assert.StartsWith("%PDF", System.Text.Encoding.ASCII.GetString(bytes, 0, 4));
    }

    [Fact]
    public void Revision_ApplyTo_ClonesIntoTarget()
    {
        var author = new Faker().Name.FullName();
        var source = new WordRevision(WordRevisionKind.Deletion, "text")
        {
            Author = author,
            Date = new DateTime(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc),
            RevisionId = 7,
        };
        var target = WordDocument.Create();

        source.ApplyTo(target.Model);

        var clone = Assert.Single(target.Elements.OfType<WordRevision>());
        Assert.Equal(WordRevisionKind.Deletion, clone.Kind);
        Assert.Equal("text", clone.Text);
        Assert.Equal(author, clone.Author);
        Assert.Equal(source.Date, clone.Date);
        Assert.Equal(7, clone.RevisionId);
        Assert.NotSame(source, clone);
    }

    #endregion

    #region Accept and reject

    [Fact]
    public void AcceptTrackedChanges_KeepsInsertions_DropsDeletions()
    {
        var doc = WordDocument.Create().AddParagraph("keep me");
        doc.AddElements(
        [
            new WordRevision(WordRevisionKind.Insertion, "stays"),
            new WordRevision(WordRevisionKind.Deletion, "goes"),
        ]);

        doc.AcceptTrackedChanges();

        Assert.Collection(
            doc.Elements,
            e => Assert.Equal("keep me", Assert.IsType<WordParagraph>(e).Text),
            e => Assert.Equal("stays", Assert.IsType<WordParagraph>(e).Text));
        Assert.Empty(doc.Elements.OfType<WordRevision>());
    }

    [Fact]
    public void RejectTrackedChanges_DropsInsertions_KeepsDeletions()
    {
        var doc = WordDocument.Create().AddParagraph("keep me");
        doc.AddElements(
        [
            new WordRevision(WordRevisionKind.Insertion, "goes"),
            new WordRevision(WordRevisionKind.Deletion, "stays"),
        ]);

        doc.RejectTrackedChanges();

        Assert.Collection(
            doc.Elements,
            e => Assert.Equal("keep me", Assert.IsType<WordParagraph>(e).Text),
            e => Assert.Equal("stays", Assert.IsType<WordParagraph>(e).Text));
        Assert.Empty(doc.Elements.OfType<WordRevision>());
    }

    [Fact]
    public void AcceptTrackedChanges_ReturnsThis_IsChainable()
    {
        var doc = WordDocument.Create();
        Assert.Same(doc, doc.AcceptTrackedChanges());
        Assert.Same(doc, doc.RejectTrackedChanges());
    }

    [Fact]
    public void AcceptTrackedChanges_NoRevisions_LeavesTheDocumentAlone()
    {
        var doc = WordDocument.Create().AddParagraph("untouched").AddSection();

        doc.AcceptTrackedChanges();

        Assert.Equal(2, doc.Elements.Count);
        Assert.Single(doc.Elements.OfType<WordSection>());
    }

    [Fact]
    public void AcceptTrackedChanges_ResolvedDocument_IsSchemaValid()
    {
        var doc = WordDocument.Create().AddParagraph("before");
        doc.AddElements(
        [
            new WordRevision(WordRevisionKind.Insertion, "in") { Author = "A" },
            new WordRevision(WordRevisionKind.Deletion, "out") { Author = "A" },
        ]);

        doc.AcceptTrackedChanges();

        Assert.Empty(Validate(doc));
    }

    [Fact]
    public void AcceptAll_Null_Throws()
    {
        WordDocument? doc = null;
        Assert.Throws<ArgumentNullException>(() => TrackedChanges.AcceptAll(doc!));
        Assert.Throws<ArgumentNullException>(() => TrackedChanges.RejectAll(doc!));
    }

    #endregion
}