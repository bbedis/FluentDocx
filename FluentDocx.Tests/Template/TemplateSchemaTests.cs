using FluentDocx.Model;

namespace FluentDocx.Template;

/// <summary>
/// Covers <see cref="TemplateEngine.Inspect"/> — reporting a template's constructs before
/// rendering, so a caller can check its data rather than discover a gap in the output.
/// </summary>
public class TemplateSchemaTests
{
    /// <summary>A template carrying one of each construct.</summary>
    private static WordDocument Template()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("Report for {{Name}}, {{Year}}");
        doc.AddParagraph("{{#each Rows}}");
        doc.AddParagraph("- {{Label}}");
        doc.AddParagraph("{{/each}}");
        doc.AddParagraph("{{#if Flag}}");
        doc.AddParagraph("Flagged.");
        doc.AddParagraph("{{/if}}");
        return doc;
    }

    [Fact]
    public void Inspect_ReportsTokensLoopsAndConditionals()
    {
        var schema = Template().InspectTemplate();

        Assert.Equal(["Name", "Year", "Label"], schema.Tokens);
        Assert.Equal(["Rows"], schema.Loops);
        Assert.Equal(["Flag"], schema.Conditionals);
    }

    [Fact]
    public void Inspect_CollapsesRepeatedNames_InOrderOfFirstAppearance()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("{{B}} then {{A}} then {{B}}");

        var schema = doc.InspectTemplate();

        Assert.Equal(["B", "A"], schema.Tokens);
    }

    [Fact]
    public void Inspect_LoopAndConditionalNames_AreNotAlsoTokens()
    {
        // {{#each Rows}} names a loop; a plain {{Rows}} would name a token.
        var schema = Template().InspectTemplate();

        Assert.DoesNotContain("Rows", schema.Tokens);
        Assert.DoesNotContain("Flag", schema.Tokens);
    }

    [Fact]
    public void Inspect_DocumentWithoutConstructs_IsEmpty()
    {
        var schema = WordDocument.Create().AddParagraph("no tokens here").InspectTemplate();

        Assert.Empty(schema.Tokens);
        Assert.Empty(schema.Loops);
        Assert.Empty(schema.Conditionals);
    }

    [Fact]
    public void Inspect_EmptyDocument_IsEmpty()
    {
        var schema = WordDocument.Create().InspectTemplate();

        Assert.Empty(schema.Tokens);
        Assert.Empty(schema.Loops);
        Assert.Empty(schema.Conditionals);
    }

    [Fact]
    public void Inspect_IgnoresElementsThatAreNotParagraphs()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow("{{Name}}"));
        doc.AddParagraph("{{Name}}");

        var schema = doc.InspectTemplate();

        Assert.Equal(["Name"], schema.Tokens);
    }

    [Fact]
    public void Inspect_Null_Throws()
    {
        WordDocument? doc = null;
        Assert.Throws<ArgumentNullException>(() => TemplateEngine.Inspect(doc!));
    }

    [Fact]
    public void Inspect_MatchesWhatApplyTemplateActuallyBinds()
    {
        // The schema is only worth having if it agrees with the renderer.
        var doc = Template();
        var schema = doc.InspectTemplate();

        doc.ApplyTemplate(new
        {
            Name = "Acme",
            Year = "2026",
            Flag = true,
            Rows = new[] { new { Label = "a" } },
        });

        var text = string.Join('\n', doc.Elements.OfType<WordParagraph>().Select(p => p.FullText));

        foreach (var name in schema.Tokens)
            Assert.DoesNotContain("{{" + name + "}}", text, StringComparison.Ordinal);
        Assert.DoesNotContain("#each", text, StringComparison.Ordinal);
        Assert.DoesNotContain("#if", text, StringComparison.Ordinal);
    }
}