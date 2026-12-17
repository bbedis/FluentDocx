using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Template;

/// <summary>
/// Covers <see cref="TemplateEngine"/> — <c>{{#each}}</c> and <c>{{#if}}</c> blocks over
/// the run-based model. Each test in the plan's acceptance list has one here.
/// </summary>
public class TemplateEngineTests
{
    private sealed record Row(string Label);

    private sealed record Data(string Title, bool Flag, Row[] Rows);

    /// <summary>Builds a template whose markers sit on paragraphs of their own.</summary>
    private static WordDocument EachTemplate()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("Title: {{Title}}");
        doc.AddParagraph("{{#each Rows}}");
        doc.AddParagraph("- {{Label}}");
        doc.AddParagraph("{{/each}}");
        doc.AddParagraph("End.");
        return doc;
    }

    #region Loops

    [Fact]
    public void Each_ThreeItems_ProducesThreeRepetitions()
    {
        var doc = EachTemplate();

        doc.ApplyTemplate(new Data("Report", true, [new Row("a"), new Row("b"), new Row("c")]));

        var paragraphs = doc.Elements.OfType<WordParagraph>().Select(p => p.FullText).ToList();
        Assert.Equal(
            ["Title: Report", "- a", "- b", "- c", "End."],
            paragraphs);
    }

    [Fact]
    public void Each_RepetitionCarriesTheSurroundingFormatting()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("{{#each Rows}}");
        doc.AddParagraph(p => { p.Text = "- {{Label}}"; p.Bold = true; p.FontSize = 14; });
        doc.AddParagraph("{{/each}}");

        doc.ApplyTemplate(new Data("", true, [new Row("a"), new Row("b")]));

        // The marker paragraphs are consumed, so what remains is the repetitions.
        var repeated = doc.Elements.OfType<WordParagraph>().ToList();
        Assert.Equal(2, repeated.Count);
        Assert.All(repeated, p =>
        {
            Assert.True(p.Bold);
            Assert.Equal(14, p.FontSize);
        });

        // Each repetition carries its own text, not the first item's.
        Assert.Equal("- a", repeated[0].FullText);
        Assert.Equal("- b", repeated[1].FullText);
    }

    [Fact]
    public void Each_EmptyCollection_ProducesNothing()
    {
        var doc = EachTemplate();

        doc.ApplyTemplate(new Data("Report", true, []));

        var paragraphs = doc.Elements.OfType<WordParagraph>().Select(p => p.FullText).ToList();
        Assert.DoesNotContain("- ", paragraphs);
        Assert.Contains("Title: Report", paragraphs);
    }

    [Fact]
    public void Each_MarkerParagraphs_AreRemoved()
    {
        var doc = EachTemplate();

        doc.ApplyTemplate(new Data("Report", true, [new Row("a")]));

        var text = string.Join('\n', doc.Elements.OfType<WordParagraph>().Select(p => p.FullText));
        Assert.DoesNotContain("#each", text, StringComparison.Ordinal);
        Assert.DoesNotContain("/each", text, StringComparison.Ordinal);
    }

    [Fact]
    public void Each_TokenSplitAcrossRunsInsideTheBody_StillExpands()
    {
        // The body paragraph is built with its text in two runs, so {{Label}} arrives split.
        var doc = WordDocument.Create();
        doc.AddParagraph("{{#each Rows}}");
        doc.AddParagraph(r => { r.Text("- {{La"); r.Text("bel}}"); });
        doc.AddParagraph("{{/each}}");

        doc.ApplyTemplate(new Data("", true, [new Row("split")]));

        Assert.Equal("- split", doc.Elements.OfType<WordParagraph>().Single().FullText);
    }

    #endregion

    #region Conditionals

    [Fact]
    public void If_False_SuppressesTheBlock()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("before");
        doc.AddParagraph("{{#if Flag}}");
        doc.AddParagraph("hidden");
        doc.AddParagraph("{{/if}}");
        doc.AddParagraph("after");

        doc.ApplyTemplate(new Data("", false, []));

        Assert.Equal(["before", "after"], doc.Elements.OfType<WordParagraph>().Select(p => p.FullText));
    }

    [Fact]
    public void If_True_KeepsTheBlock()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("before");
        doc.AddParagraph("{{#if Flag}}");
        doc.AddParagraph("shown");
        doc.AddParagraph("{{/if}}");
        doc.AddParagraph("after");

        doc.ApplyTemplate(new Data("", true, []));

        Assert.Equal(["before", "shown", "after"], doc.Elements.OfType<WordParagraph>().Select(p => p.FullText));
    }

    #endregion

    #region Nesting and binding

    [Fact]
    public void NestedBlocks_Resolve()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("{{#each Rows}}");
        doc.AddParagraph("{{#if Flag}}");
        doc.AddParagraph("- {{Label}}");
        doc.AddParagraph("{{/if}}");
        doc.AddParagraph("{{/each}}");

        doc.ApplyTemplate(new Data("", true, [new Row("a"), new Row("b")]));

        Assert.Equal(["- a", "- b"], doc.Elements.OfType<WordParagraph>().Select(p => p.FullText));
    }

    [Fact]
    public void NestedBlock_InsideALoop_SeescloseAndOpenScopes()
    {
        // The inner conditional's name is unbound at the item, so it falls back to the
        // document's data — the whole point of a scope stack.
        var doc = WordDocument.Create();
        doc.AddParagraph("{{#if Flag}}");
        doc.AddParagraph("{{#each Rows}}");
        doc.AddParagraph("{{Label}}");
        doc.AddParagraph("{{/each}}");
        doc.AddParagraph("{{/if}}");

        doc.ApplyTemplate(new Data("", true, [new Row("x"), new Row("y")]));

        Assert.Equal(["x", "y"], doc.Elements.OfType<WordParagraph>().Select(p => p.FullText));
    }

    [Fact]
    public void Token_BindsByPropertyName_CaseInsensitively()
    {
        var doc = WordDocument.Create().AddParagraph("{{title}}");

        doc.ApplyTemplate(new Data("Report", true, []));

        Assert.Equal("Report", doc.Elements.OfType<WordParagraph>().Single().FullText);
    }

    [Fact]
    public void Token_WithNoMatchingProperty_IsLeftInPlace()
    {
        var doc = WordDocument.Create().AddParagraph("{{Missing}}");

        doc.ApplyTemplate(new Data("Report", true, []));

        // Blanking it would hide the typo behind a document that looks filled.
        Assert.Equal("{{Missing}}", doc.Elements.OfType<WordParagraph>().Single().FullText);
    }

    [Fact]
    public void OpenerWithNoCloser_IsLeftAlone()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("{{#each Rows}}");
        doc.AddParagraph("- {{Label}}");

        doc.ApplyTemplate(new Data("", true, [new Row("a")]));

        // Nothing expanded, so the opener stays — and with it the body's token, which never
        // finds an item to bind against.
        Assert.Equal(
            ["{{#each Rows}}", "- {{Label}}"],
            doc.Elements.OfType<WordParagraph>().Select(p => p.FullText));
    }

    [Fact]
    public void ApplyTemplate_ReturnsThis_IsChainable()
    {
        var doc = WordDocument.Create();
        Assert.Same(doc, doc.ApplyTemplate(new Data("", true, [])));
    }

    #endregion

    #region Binding edges

    private sealed record Edge(string? Text, bool Flag, DateTime When, int Number, object? Anything, Row[] Rows);

    [Fact]
    public void ApplyTemplate_CarriesNonParagraphElementsThrough()
    {
        // A table sits inside the block body, so the walk has to skip past it when looking
        // for the closer and carry it through when emitting.
        var doc = WordDocument.Create();
        doc.AddParagraph("{{#each Rows}}");
        doc.AddParagraph("- {{Label}}");
        doc.AddTable(t => t.AddRow("a", "b"));
        doc.AddParagraph("{{/each}}");

        doc.ApplyTemplate(new Data("", true, [new Row("x")]));

        Assert.Collection(
            doc.Elements,
            e => Assert.Equal("- x", Assert.IsType<WordParagraph>(e).FullText),
            e => Assert.IsType<WordTable>(e));
    }

    [Fact]
    public void Each_UnboundName_ProducesNothing()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("{{#each Missing}}");
        doc.AddParagraph("- {{Label}}");
        doc.AddParagraph("{{/each}}");

        doc.ApplyTemplate(new Data("", true, []));

        Assert.Empty(doc.Elements);
    }

    [Fact]
    public void Each_ValueThatIsNotACollection_ProducesNothing()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("{{#each Number}}");
        doc.AddParagraph("- {{Label}}");
        doc.AddParagraph("{{/each}}");

        doc.ApplyTemplate(new Edge("", true, default, 3, null, []));

        Assert.Empty(doc.Elements);
    }

    [Theory]
    [InlineData(null, false)]
    [InlineData("", false)]
    [InlineData("yes", true)]
    public void If_StringIsFalsyOnlyWhenEmpty(string? value, bool expected)
    {
        var doc = Conditional();

        doc.ApplyTemplate(new Edge(value, true, default, 0, null, []));

        Assert.Equal(expected, doc.Elements.Any());
    }

    [Fact]
    public void If_UnboundName_IsFalsy()
    {
        var doc = Conditional();

        doc.ApplyTemplate(new Data("", true, []));

        Assert.Empty(doc.Elements);
    }

    [Fact]
    public void If_AnyOtherValue_IsTruthy()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("{{#if Anything}}");
        doc.AddParagraph("shown");
        doc.AddParagraph("{{/if}}");

        doc.ApplyTemplate(new Edge("", true, default, 0, new Row("x"), []));

        Assert.Single(doc.Elements);
    }

    [Fact]
    public void Token_NullValue_BlanksTheToken()
    {
        var doc = WordDocument.Create().AddParagraph("[{{Text}}]");

        doc.ApplyTemplate(new Edge(null, true, default, 0, null, []));

        Assert.Equal("[]", doc.Elements.OfType<WordParagraph>().Single().FullText);
    }

    [Fact]
    public void Token_DateUsesTheInvariantFormat()
    {
        var doc = WordDocument.Create().AddParagraph("{{When}}");

        doc.ApplyTemplate(new Edge("", true, new DateTime(2026, 12, 6, 13, 45, 0), 0, null, []));

        // InvariantCulture, so the output does not depend on the host's locale.
        Assert.Equal("12/06/2026 13:45:00", doc.Elements.OfType<WordParagraph>().Single().FullText);
    }

    private static WordDocument Conditional()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("{{#if Text}}");
        doc.AddParagraph("shown");
        doc.AddParagraph("{{/if}}");
        return doc;
    }

    #endregion

    #region List items

    [Fact]
    public void Token_InABullet_ResolvesAgainstTheData()
    {
        var doc = WordDocument.Create();
        doc.AddBullet("Name: {{Title}}");

        doc.ApplyTemplate(new Data("Report", true, []));

        Assert.Equal("Name: Report", doc.Elements.OfType<WordListItem>().Single().FullText);
    }

    [Fact]
    public void Each_BodyWithABullet_ResolvesPerItem()
    {
        // Blocks stay paragraph-level; the list item inside the body is content,
        // and its token resolves against each repeated item.
        var doc = WordDocument.Create();
        doc.AddParagraph("{{#each Rows}}");
        doc.AddBullet("{{Label}}");
        doc.AddParagraph("{{/each}}");

        doc.ApplyTemplate(new Data("", true, [new Row("a"), new Row("b")]));

        Assert.Equal(["a", "b"], doc.Elements.OfType<WordListItem>().Select(i => i.FullText));
    }

    [Fact]
    public void Inspect_BulletToken_IsReported()
    {
        var doc = WordDocument.Create();
        doc.AddBullet("Name: {{Title}}");

        var schema = doc.InspectTemplate();

        Assert.Contains("Title", schema.Tokens);
    }

    #endregion

    #region Integration

    [Fact]
    public void ApplyTemplate_EmitsTheExpandedDocument()
    {
        var doc = EachTemplate();
        doc.ApplyTemplate(new Data("Report", true, [new Row("a"), new Row("b")]));

        using var ms = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(doc, ms);

        using var opened = WordprocessingDocument.Open(new MemoryStream(ms.ToArray()), false);
        var body = opened.MainDocumentPart!.Document!.Body!;

        var texts = body.Descendants<Text>().Select(t => t.Text).ToList();
        Assert.Contains("Title: Report", texts);
        Assert.Contains("- a", texts);
        Assert.Contains("- b", texts);
        Assert.DoesNotContain("#each", texts);
    }

    #endregion
}