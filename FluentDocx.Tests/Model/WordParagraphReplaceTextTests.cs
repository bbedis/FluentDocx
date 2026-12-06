using FluentDocx.Model;

namespace FluentDocx.Tests.Model;

/// <summary>
/// Covers <see cref="WordParagraph.ReplaceText"/> — the run-level mechanics the template
/// layer is built on. It is public because a paragraph owns its runs, and the template
/// engine is written against <c>Model/</c>'s public surface.
/// </summary>
public class WordParagraphReplaceTextTests
{
    /// <summary>Builds a document holding one multi-run paragraph, and returns it.</summary>
    private static WordParagraph MultiRun(params string[] spans)
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r =>
        {
            foreach (var span in spans)
                r.Text(span);
        });
        return doc.Elements.OfType<WordParagraph>().Single();
    }

    [Fact]
    public void ReplaceText_SingleRunParagraph_Substitutes()
    {
        var paragraph = WordDocument.Create().AddParagraph("Hello, {{Name}}!")
            .Elements.OfType<WordParagraph>().Single();

        paragraph.ReplaceText("{{Name}}", "World");

        Assert.Equal("Hello, World!", paragraph.Text);
    }

    [Fact]
    public void ReplaceText_TokenSplitAcrossRuns_Substitutes()
    {
        // The token arrives in two pieces; joining the runs is what makes this work.
        var paragraph = MultiRun("Hello, {{Na", "me}}!");

        paragraph.ReplaceText("{{Name}}", "World");

        Assert.Equal("Hello, World!", string.Concat(paragraph.Runs.Select(r => r.Text)));
    }

    [Fact]
    public void ReplaceText_NullReplacement_RemovesTheToken()
    {
        var paragraph = MultiRun("a{{X}}b");

        paragraph.ReplaceText("{{X}}", null);

        Assert.Equal("ab", string.Concat(paragraph.Runs.Select(r => r.Text)));
    }

    [Fact]
    public void ReplaceText_KeepsTheFormattingOfEveryRun()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r =>
        {
            r.Bold().Text("bold {{X}} ");
            r.Italic().Text("italic tail");
        });
        var paragraph = doc.Elements.OfType<WordParagraph>().Single();

        paragraph.ReplaceText("{{X}}", "value");

        var runs = paragraph.Runs.ToList();
        Assert.All(runs, r => Assert.NotEmpty(r.Text));
        Assert.Contains("value", runs[0].Text, StringComparison.Ordinal);
        Assert.Equal("italic tail", runs[1].Text);
    }

    [Fact]
    public void ReplaceText_TokenAbsent_LeavesTheTextAlone()
    {
        var paragraph = MultiRun("untouched");

        paragraph.ReplaceText("{{X}}", "value");

        Assert.Equal("untouched", string.Concat(paragraph.Runs.Select(r => r.Text)));
    }

    [Fact]
    public void ReplaceText_ReplacesEveryOccurrence()
    {
        var paragraph = MultiRun("{{X}} and {{X}}");

        paragraph.ReplaceText("{{X}}", "v");

        Assert.Equal("v and v", string.Concat(paragraph.Runs.Select(r => r.Text)));
    }

    [Fact]
    public void ReplaceText_NullToken_Throws()
    {
        var paragraph = WordDocument.Create().AddParagraph("text")
            .Elements.OfType<WordParagraph>().Single();

        Assert.Throws<ArgumentNullException>(() => paragraph.ReplaceText(null!, "value"));
    }
}