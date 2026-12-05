using FluentDocx.Model;

namespace FluentDocx.Tests.Model;

public class WordDocumentReplaceTests
{
    [Fact]
    public void Replace_FragmentedRunsWithLongerValue_PadsLastRun()
    {
        // The token must be split across runs: when run[0] alone holds the whole
        // token, the back-compat Text setter rewrites it and the run-splitting
        // loop skips the paragraph. Splitting ("{{na" + "" + "me}}") forces the
        // splitting path — the empty run takes the empty-span branch and the
        // 10-char value overflows the runs, padding the tail onto the last run.
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Text("{{na").Text("").Text("me}}"));

        doc.Replace("name", "XXXXXXXXXX");

        var paragraph = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.Equal("XXXXXXXXXX", string.Concat(paragraph.Runs.Select(run => run.Text)));
    }

    [Fact]
    public void Replace_FragmentedRuns_SplitsTokenAcrossRuns()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(r => r.Text("Hello {{na").Text("me}}!"));

        doc.Replace("name", "World");

        var paragraph = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.Equal("Hello World!", string.Concat(paragraph.Runs.Select(run => run.Text)));
    }
}