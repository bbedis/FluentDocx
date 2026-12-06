using FluentDocx.Model;

namespace FluentDocx.Tests.Model;

/// <summary>
/// Covers <see cref="DocumentModel"/> directly — the content owner that
/// <see cref="WordDocument"/> builds over. These tests exist because the model used to be
/// private fields inside <see cref="WordDocument"/>; the seams are now named, so they are
/// tested by name rather than only through the fluent surface.
/// </summary>
public class DocumentModelTests
{
    [Fact]
    public void Add_AppendsInDocumentOrder()
    {
        var model = new DocumentModel();

        model.Add(new WordParagraph("first"));
        model.Add(new WordParagraph("second"));

        Assert.Collection(
            model.Elements,
            e => Assert.Equal("first", Assert.IsType<WordParagraph>(e).Text),
            e => Assert.Equal("second", Assert.IsType<WordParagraph>(e).Text));
    }

    [Fact]
    public void Add_Null_Throws()
    {
        var model = new DocumentModel();

        Assert.Throws<ArgumentNullException>(() => model.Add(null!));
        Assert.Empty(model.Elements);
    }

    [Fact]
    public void AddRange_AppendsEveryElement_PreservingOrder()
    {
        var model = new DocumentModel();

        model.AddRange([new WordParagraph("a"), new WordHyperlink("b", "https://example.com")]);

        Assert.Equal(2, model.Elements.Count);
        Assert.IsType<WordParagraph>(model.Elements[0]);
        Assert.IsType<WordHyperlink>(model.Elements[1]);
    }

    [Fact]
    public void AddRange_Null_Throws()
    {
        var model = new DocumentModel();

        Assert.Throws<ArgumentNullException>(() => model.AddRange(null!));
    }

    [Fact]
    public void DefineStyle_RegistersByName_LastRegistrationWins()
    {
        var doc = WordDocument.Create();

        doc.Style("Title", s => s.Bold = true);
        doc.Style("Title", s => s.Italic = true);

        // Both calls named "Title"; the dictionary holds one entry, the second one's.
        Assert.Single(doc.Model.Styles);
        Assert.True(doc.Model.Styles["Title"].Italic);
        Assert.False(doc.Model.Styles["Title"].Bold ?? false);
    }

    [Fact]
    public void DefineStyle_Null_Throws()
    {
        var model = new DocumentModel();

        Assert.Throws<ArgumentNullException>(() => model.DefineStyle(null!));
    }

    [Fact]
    public void AppendFrom_CopiesElements_IntoTheTarget()
    {
        var source = WordDocument.Create().AddParagraph("payload");
        var target = WordDocument.Create();

        target.Model.AppendFrom(source.Model);

        var paragraph = Assert.Single(target.Elements.OfType<WordParagraph>());
        Assert.Equal("payload", paragraph.Text);
        Assert.NotSame(source.Elements[0], paragraph);
    }

    [Fact]
    public void AppendFrom_DoesNotCarryStyles_OrPageContent()
    {
        // Content travels; the document's own description does not. A merge inherits the
        // target's styles and header, not the source's.
        var source = WordDocument.Create()
            .AddParagraph("content")
            .Style("Title", s => s.Bold = true)
            .Header(h => h.Text("source header"));
        var target = WordDocument.Create();

        target.Model.AppendFrom(source.Model);

        Assert.Empty(target.Model.Styles);
        Assert.Null(target.Model.HeaderContent);
        Assert.Single(target.Elements);
    }

    [Fact]
    public void AppendFrom_Null_Throws()
    {
        var model = new DocumentModel();

        Assert.Throws<ArgumentNullException>(() => model.AppendFrom(null!));
    }

    [Fact]
    public void CloneContent_IsADeepCopyOfTheElements()
    {
        var model = WordDocument.Create()
            .AddParagraph("clone me")
            .AddTable(t => t.AddRow("a", "b"))
            .Model;

        var clone = model.CloneContent();

        Assert.Equal(model.Elements.Count, clone.Elements.Count);
        for (var i = 0; i < clone.Elements.Count; i++)
            Assert.NotSame(model.Elements[i], clone.Elements[i]);

        // Mutating the clone must not reach back into the original.
        Assert.IsType<WordParagraph>(clone.Elements[0]).Text = "changed";
        Assert.Equal("clone me", Assert.IsType<WordParagraph>(model.Elements[0]).Text);
    }

    [Fact]
    public void OutputPath_RoundTrips()
    {
        var model = new DocumentModel { OutputPath = "/tmp/somewhere.docx" };

        Assert.Equal("/tmp/somewhere.docx", model.OutputPath);
    }

    [Fact]
    public void Defaults_ArePortrait_WithNoWatermarkOrOutputPath()
    {
        var model = new DocumentModel();

        Assert.Equal(WordPageOrientation.Portrait, model.PageOrientation);
        Assert.Null(model.Watermark);
        Assert.Null(model.HeaderContent);
        Assert.Null(model.FooterContent);
        Assert.Null(model.OutputPath);
        Assert.NotNull(model.Properties);
    }
}