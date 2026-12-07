using FluentDocx.Model;

namespace FluentDocx.Tests.Model;

/// <summary>
/// <see cref="WordParagraph.FromRuns"/> — the public route to a paragraph with more than one
/// run. A consumer accumulating <see cref="WordElement"/>s had no other: <c>WordRun</c> is
/// internal and nothing public attached one to a paragraph.
/// </summary>
/// <remarks>
/// This is what lets a layout reproduce a name whose first name is tracked and bold and whose
/// last name is plain — two runs in one paragraph, as the supplied template stores it.
/// </remarks>
public class WordParagraphRunsTests
{
    [Fact]
    public void FromRuns_BuildsOneRunPerTextCall()
    {
        var paragraph = WordParagraph.FromRuns(run => run
            .Bold().Text("First ")
            .Text("Last"));

        Assert.Equal(2, paragraph.Runs.Count);
        Assert.Equal("First Last", paragraph.FullText);
    }

    [Fact]
    public void FromRuns_AppliesFormattingToTheRunItPrecedes()
    {
        var paragraph = WordParagraph.FromRuns(run => run
            .Bold().FontSize(26).FontName("Calibri").Text("B E N ")
            .FontSize(26).FontName("Calibri").Text("LEROY"));

        // The state configures the run it precedes and resets after it, so the second run is
        // plain — which is exactly what the template's name needs.
        Assert.True(paragraph.Runs[0].Bold);
        Assert.Null(paragraph.Runs[1].Bold);
        Assert.Equal(26, paragraph.Runs[1].FontSize);
        Assert.Equal("Calibri", paragraph.Runs[1].FontName);
    }

    [Fact]
    public void FromRuns_PreservesRunOrder()
    {
        var paragraph = WordParagraph.FromRuns(run => run
            .Text("one").Text("two").Text("three"));

        Assert.Equal(["one", "two", "three"], paragraph.Runs.Select(run => run.Text));
    }

    [Fact]
    public void FromRuns_NullConfigure_Throws()
        => Assert.Throws<ArgumentNullException>(
            () => WordParagraph.FromRuns(null!));
}