using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Comment support: the model, the fluent API, DOCX serialization (comments part +
/// anchored range), PDF rendering, and load round-tripping.
/// </summary>
public class CommentTests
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

    #region Model

    [Fact]
    public void Comment_Ctor_SetsText()
        => Assert.Equal("a comment", new WordComment("a comment").Text);

    [Fact]
    public void Comment_NullText_Throws()
        => Assert.Throws<ArgumentNullException>(() => new WordComment(null!));

    [Fact]
    public void Comment_EmptyCtor_DefaultsToEmptyFields()
    {
        var comment = new WordComment();

        Assert.Equal(string.Empty, comment.Text);
        Assert.Equal(string.Empty, comment.Author);
        Assert.Null(comment.Initials);
        Assert.Null(comment.Date);
        Assert.Equal(0, comment.CommentId);
    }

    [Fact]
    public void Append_Comment_ClonesEveryField()
    {
        var date = new DateTime(2026, 12, 5, 10, 30, 0);
        var source = WordDocument.Create();
        source.AddElements([new WordComment("kept")
        {
            Author = "Ada",
            Initials = "AB",
            Date = date,
            CommentId = 7,
        }]);

        var target = WordDocument.Create();
        target.Append(source);

        var comment = Assert.Single(target.Elements.OfType<WordComment>());
        Assert.Equal("kept", comment.Text);
        Assert.Equal("Ada", comment.Author);
        Assert.Equal("AB", comment.Initials);
        Assert.Equal(date, comment.Date);
        Assert.Equal(7, comment.CommentId);
    }

    #endregion

    #region Fluent API

    [Fact]
    public void AddComment_Text_AddsElementAndChains()
    {
        var doc = WordDocument.Create();

        Assert.Same(doc, doc.AddComment("review this"));
        Assert.Single(doc.Elements.OfType<WordComment>());
    }

    [Fact]
    public void AddComment_Configure_AddsConfiguredElement()
    {
        var doc = WordDocument.Create();

        doc.AddComment(c => c.Text = "configured").AddComment(c => c.Author = "Ada");

        var comments = doc.Elements.OfType<WordComment>().ToList();
        Assert.Equal(2, comments.Count);
        Assert.Equal("Ada", comments[1].Author);
    }

    [Fact]
    public void AddComment_NullText_Throws()
    {
        var doc = WordDocument.Create();
        Assert.Throws<ArgumentNullException>(() => doc.AddComment((string)null!));
    }

    [Fact]
    public void AddComment_NullConfigure_Throws()
    {
        var doc = WordDocument.Create();
        Action<WordComment> configure = null!;

        Assert.Throws<ArgumentNullException>(() => doc.AddComment(configure));
    }

    #endregion

    #region DOCX serialization

    [Fact]
    public void Serialize_Comment_EmitsCommentsPart()
    {
        var doc = WordDocument.Create();
        doc.AddComment("body comment");

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);

        Assert.NotNull(d.MainDocumentPart!.WordprocessingCommentsPart);
        Assert.Single(d.MainDocumentPart.WordprocessingCommentsPart.Comments!.Elements<Comment>());
    }

    [Fact]
    public void Serialize_Comment_EmitsPairedRangeAndReference()
    {
        var doc = WordDocument.Create();
        doc.AddComment("anchored");

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var body = d.MainDocumentPart!.Document!.Body!;

        var start = Assert.Single(body.Descendants<CommentRangeStart>());
        var end = Assert.Single(body.Descendants<CommentRangeEnd>());
        var reference = Assert.Single(body.Descendants<CommentReference>());

        // Word requires the three to agree on an id, or the comment is dropped.
        Assert.Equal("0", start.Id!.Value);
        Assert.Equal("0", end.Id!.Value);
        Assert.Equal("0", reference.Id!.Value);
    }

    [Fact]
    public void Serialize_Comment_WritesAuthorInitialsAndDate()
    {
        var doc = WordDocument.Create();
        doc.AddComment(c =>
        {
            c.Text = "with attribution";
            c.Author = "Ada Lovelace";
            c.Initials = "AL";
            c.Date = new DateTime(2026, 12, 5, 9, 0, 0);
        });

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var comment = Assert.Single(d.MainDocumentPart!.WordprocessingCommentsPart!.Comments!.Elements<Comment>());

        Assert.Equal("Ada Lovelace", comment.Author!.Value);
        Assert.Equal("AL", comment.Initials!.Value);
        Assert.Equal(new DateTime(2026, 12, 5, 9, 0, 0), comment.Date!.Value);
        Assert.Contains(comment.Descendants<Text>(), t => t.Text == "with attribution");
    }

    [Fact]
    public void Serialize_Comment_WithoutAuthor_OmitsAuthorAttribute()
    {
        var doc = WordDocument.Create();
        doc.AddComment("anonymous");

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var comment = Assert.Single(d.MainDocumentPart!.WordprocessingCommentsPart!.Comments!.Elements<Comment>());

        Assert.Null(comment.Author);
        Assert.Null(comment.Initials);
        Assert.Null(comment.Date);
    }

    [Fact]
    public void Serialize_MultipleComments_AreNumberedSequentially()
    {
        var doc = WordDocument.Create();
        doc.AddComment("first").AddComment("second").AddComment("third");

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var ids = d.MainDocumentPart!.WordprocessingCommentsPart!.Comments!
            .Elements<Comment>()
            .Select(c => c.Id!.Value)
            .ToList();

        Assert.Equal(["0", "1", "2"], ids);
    }

    [Fact]
    public void Serialize_ExplicitCommentId_Wins()
    {
        var doc = WordDocument.Create();
        doc.AddElements([new WordComment("explicit") { CommentId = 42 }]);

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var comment = Assert.Single(d.MainDocumentPart!.WordprocessingCommentsPart!.Comments!.Elements<Comment>());

        Assert.Equal("42", comment.Id!.Value);
    }

    [Fact]
    public void Serialize_DocWithoutComments_DoesNotEmitCommentsPart()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("no comments here");

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);

        Assert.Null(d.MainDocumentPart!.WordprocessingCommentsPart);
    }

    #endregion

    #region PDF

    [Fact]
    public void Pdf_Comment_ProducesValidOutput()
    {
        var doc = WordDocument.Create();
        doc.AddComment("a comment");

        var bytes = ExportPdf(doc);

        Assert.NotEmpty(bytes);
        Assert.Equal((byte)0x25, bytes[0]); // %PDF magic
    }

    [Fact]
    public void Pdf_Comment_WithAuthor_ProducesValidOutput()
    {
        var doc = WordDocument.Create();
        doc.AddComment(c => { c.Text = "attributed"; c.Author = "Ada"; });

        var bytes = ExportPdf(doc);

        Assert.NotEmpty(bytes);
        Assert.Equal((byte)0x25, bytes[0]);
    }

    #endregion

    #region Load round-trip

    [Fact]
    public void Load_DocWithComment_RestoresCommentElement()
    {
        var source = WordDocument.Create();
        source.AddParagraph("text").AddComment("the comment");

        using var rendered = new MemoryStream(Render(source));
        var loaded = WordDocument.Load(rendered);

        var comment = Assert.Single(loaded.Elements.OfType<WordComment>());
        Assert.Equal("the comment", comment.Text);
        Assert.Equal(0, comment.CommentId);
    }

    [Fact]
    public void Load_ReloadedComment_KeepsAttribution()
    {
        var source = WordDocument.Create();
        source.AddComment(c =>
        {
            c.Text = "attributed";
            c.Author = "Ada";
            c.Initials = "AL";
        });

        using var rendered = new MemoryStream(Render(source));
        var loaded = WordDocument.Load(rendered);

        var comment = Assert.Single(loaded.Elements.OfType<WordComment>());
        Assert.Equal("attributed", comment.Text);
        Assert.Equal("Ada", comment.Author);
        Assert.Equal("AL", comment.Initials);
        Assert.Equal(0, comment.CommentId);
    }

    [Fact]
    public void Load_DocWithoutComments_HasNoCommentElements()
    {
        var source = WordDocument.Create();
        source.AddParagraph("plain");

        using var rendered = new MemoryStream(Render(source));
        var loaded = WordDocument.Load(rendered);

        Assert.Empty(loaded.Elements.OfType<WordComment>());
    }

    #endregion

    #region Comment part writer / element factory (internals)

    [Fact]
    public void CommentPartWriter_AutoIds_StartAtZeroAndIncrement()
    {
        var writer = new CommentPartWriter();

        Assert.Equal(0, writer.NextCommentId(0));
        Assert.Equal(1, writer.NextCommentId(0));
        Assert.Equal(2, writer.NextCommentId(0));
    }

    [Fact]
    public void CommentPartWriter_ExplicitId_IsReturnedUnchanged()
        => Assert.Equal(9, new CommentPartWriter().NextCommentId(9));

    [Fact]
    public void CommentPartWriter_NegativeRequestedId_FallsBackToAutoNumbering()
        => Assert.Equal(0, new CommentPartWriter().NextCommentId(-3));

    [Fact]
    public void CommentPartWriter_Comments_CreatesPartOnce()
    {
        using var word = WordprocessingDocument.Create(new MemoryStream(), WordprocessingDocumentType.Document);
        var main = word.AddMainDocumentPart();
        var writer = new CommentPartWriter();

        var first = writer.Comments(main);
        var second = writer.Comments(main);

        Assert.Same(first, second);
        Assert.NotNull(main.WordprocessingCommentsPart);
        Assert.Empty(first.Elements<Comment>());
    }

    [Fact]
    public void CommentPartWriter_NullMainPart_Throws()
        => Assert.Throws<ArgumentNullException>(() => new CommentPartWriter().Comments(null!));

    [Fact]
    public void CommentElementFactory_CreateComment_HoldsTextAndId()
    {
        var comment = CommentElementFactory.CreateComment(3, new WordComment("text"));

        Assert.Equal("3", comment.Id!.Value);
        Assert.Equal("text", comment.InnerText);
    }

    [Fact]
    public void CommentElementFactory_CreateComment_NullComment_Throws()
        => Assert.Throws<ArgumentNullException>(() => CommentElementFactory.CreateComment(1, null!));

    [Fact]
    public void CommentElementFactory_CommentRangeParagraph_PointsAtId()
    {
        var paragraph = CommentElementFactory.CreateCommentRangeParagraph(6);

        Assert.Equal("6", paragraph.Descendants<CommentRangeStart>().Single().Id!.Value);
        Assert.Equal("6", paragraph.Descendants<CommentRangeEnd>().Single().Id!.Value);
        Assert.Equal("6", paragraph.Descendants<CommentReference>().Single().Id!.Value);
    }

    #endregion
}