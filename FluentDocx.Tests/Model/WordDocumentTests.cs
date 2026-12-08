using Bogus;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Model;

public class WordDocumentTests
{
    [Fact]
    public void FluentChain_BuildsExpectedModel()
    {
        var doc = WordDocument.Create()
            .AddHeading("Rapport annuel", 1)
            .AddParagraph("Voici le rapport.")
            .AddTable(t => t.AddRow("Année", "CA").AddRow("2025", "150 000 €"));

        // Order is preserved: heading, paragraph, table.
        Assert.Collection(
            doc.Elements,
            e => Assert.IsType<WordParagraph>(e),
            e => Assert.IsType<WordParagraph>(e),
            e => Assert.IsType<WordTable>(e));

        var heading = Assert.Single(doc.Elements.OfType<WordParagraph>(), p => p.HeadingLevel is not null);
        Assert.Equal(1, heading.HeadingLevel);
        Assert.Equal("Rapport annuel", heading.Text);

        var tbl = Assert.Single(doc.Elements.OfType<WordTable>());
        Assert.Equal(2, tbl.Rows.Count);
        Assert.Equal("CA", tbl.Rows[0].Cells[1].Text);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(-1)]
    [InlineData(10)]
    public void AddHeading_InvalidLevel_Throws(int level)
        => Assert.Throws<ArgumentOutOfRangeException>(
            () => WordDocument.Create().AddHeading("x", level));

    [Theory]
    [InlineData(1)]
    [InlineData(9)]
    public void AddHeading_BoundaryLevels_AreAllowed(int level)
        => Assert.Equal(level,
            WordDocument.Create().AddHeading("h", level).Elements.OfType<WordParagraph>().Single().HeadingLevel);

    [Fact]
    public void Create_NullPath_Throws()
        // Cast required: Create now has both a (string) and an (EngineOptions) overload, so a
        // bare null is ambiguous. That is the safe outcome — a compile error here beats a null
        // silently binding to the options overload and creating a document instead of throwing.
        => Assert.Throws<ArgumentNullException>(() => WordDocument.Create((string)null!));

    [Fact]
    public void Create_NullOptions_Throws()
        => Assert.Throws<ArgumentNullException>(() => WordDocument.Create((EngineOptions)null!));

    [Fact]
    public void Create_WithPath_StoresPath_ForLaterSave()
    {
        // Stored path is internal; exercise it via the public round-trip in Task 5.
        var doc = WordDocument.Create("any.docx");
        Assert.NotNull(doc);
        Assert.Empty(doc.Elements);
    }

    [Fact]
    public void AddParagraph_NullText_BecomesEmpty()
    {
        var p = WordDocument.Create().AddParagraph((string)null!).Elements.OfType<WordParagraph>().Single();
        Assert.Equal(string.Empty, p.Text);
    }

    [Fact]
    public void AddParagraph_EmptyText_KeepsEmptyRun()
    {
        var p = WordDocument.Create().AddParagraph(string.Empty).Elements.OfType<WordParagraph>().Single();
        Assert.Equal(string.Empty, p.Text);
    }

    [Fact]
    public void AddParagraph_ConfigureLambda_SetsFormatting()
    {
        var p = WordDocument
            .Create()
            .AddParagraph(cfg =>
            {
                cfg.Text = "Styled";
                cfg.Bold = true;
                cfg.Italic = true;
                cfg.FontSize = 14;
            })
            .Elements.OfType<WordParagraph>().Single();

        Assert.Equal("Styled", p.Text);
        Assert.True(p.Bold);
        Assert.True(p.Italic);
        Assert.Equal(14, p.FontSize);
        Assert.Null(p.HeadingLevel);
    }

    [Fact]
    public void AddTable_EmptyCell_Allowed()
    {
        var row = WordDocument.Create()
            .AddTable(t => t.AddRow("", "ok"))
            .Elements.OfType<WordTable>().Single()
            .Rows.Single();

        Assert.Equal(string.Empty, row.Cells[0].Text);
        Assert.Equal("ok", row.Cells[1].Text);
    }

    [Fact]
    public void AddTable_NullCellText_BecomesEmpty()
    {
        var cell = WordDocument.Create()
            .AddTable(t => t.AddRow(new string[] { null! }))
            .Elements.OfType<WordTable>().Single()
            .Rows.Single()
            .Cells.Single();

        Assert.Equal(string.Empty, cell.Text);
    }

    // --- v2: sections / headers / footers (public surface only) ---

    [Fact]
    public void AddSection_AppendsSectionElement_KeepingOrder()
    {
        var doc = WordDocument.Create()
            .AddParagraph("a")
            .AddSection()
            .AddParagraph("b");

        Assert.Collection(
            doc.Elements,
            e => Assert.IsType<WordParagraph>(e),
            e => Assert.Equal("WordSection", e.GetType().Name),
            e => Assert.IsType<WordParagraph>(e));
    }

    [Fact]
    public void AddSection_ReturnsThis_IsChainable()
    {
        var doc = WordDocument.Create();
        Assert.Same(doc, doc.AddSection());
    }

    [Fact]
    public void Header_NullConfigure_Throws()
        => Assert.Throws<ArgumentNullException>(
            () => WordDocument.Create().Header(null!));

    [Fact]
    public void Footer_NullConfigure_Throws()
        => Assert.Throws<ArgumentNullException>(
            () => WordDocument.Create().Footer(null!));

    [Fact]
    public void PropertiesModel_ExposesTheConfiguredMetadata()
    {
        var author = new Faker().Name.FullName();
        var doc = WordDocument.Create()
            .Properties(p =>
            {
                p.Author = author;
                p.Title = "Rapport";
            });

        // The accessor is the read side of Properties(...): same instance, same values.
        Assert.Equal(author, doc.PropertiesModel.Author);
        Assert.Equal("Rapport", doc.PropertiesModel.Title);
        Assert.Same(doc.Model.Properties, doc.PropertiesModel);
    }
}
