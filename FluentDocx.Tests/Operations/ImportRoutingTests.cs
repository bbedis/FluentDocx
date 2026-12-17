using FluentDocx.Model;

namespace FluentDocx.Tests.Operations;

/// <summary>
/// FR-25 slice 1 — <c>Load</c> and <c>LoadAsync</c> route a path by its extension: markup
/// imports, <c>.docx</c> loads as it always did, and an unrecognised extension still
/// throws. Routing is an addition, not a change of behaviour for a <c>.docx</c> caller.
/// </summary>
public class ImportRoutingTests : IDisposable
{
    private readonly List<string> _temporaryFiles = [];

    private string WriteFile(string name, string contents)
    {
        var path = Path.Combine(Path.GetTempPath(), $"fluentdocx-route-{Guid.NewGuid():N}-{name}");
        File.WriteAllText(path, contents);
        _temporaryFiles.Add(path);
        return path;
    }

    public void Dispose()
    {
        foreach (var path in _temporaryFiles)
        {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData("report.html")]
    [InlineData("report.htm")]
    [InlineData("REPORT.HTML")]
    public void Load_MarkupExtension_Imports(string name)
    {
        var path = WriteFile(name, "<h1>Routed</h1><p>Body</p>");

        var doc = WordDocument.Load(path);

        Assert.Equal(["Routed", "Body"], doc.Elements.OfType<WordParagraph>().Select(p => p.FullText));
    }

    [Theory]
    [InlineData("notes.md")]
    [InlineData("notes.markdown")]
    [InlineData("NOTES.MD")]
    public void Load_MarkdownExtension_Imports(string name)
    {
        var path = WriteFile(name, "# Routed\n\n- one\n");

        var doc = WordDocument.Load(path);

        var heading = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.Equal("Routed", heading.FullText);
        Assert.Equal(1, heading.HeadingLevel);
        Assert.Equal("one", Assert.Single(doc.Elements.OfType<WordListItem>()).FullText);
    }

    [Fact]
    public async Task LoadAsync_MarkdownExtension_Imports()
    {
        var path = WriteFile("async.md", "## Async\n");

        var doc = await WordDocument.LoadAsync(path);

        var paragraph = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.Equal(2, paragraph.HeadingLevel);
    }

    [Fact]
    public async Task LoadAsync_MarkupExtension_Imports()
    {
        var path = WriteFile("async.html", "<h2>Async</h2>");

        var doc = await WordDocument.LoadAsync(path);

        var paragraph = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.Equal(2, paragraph.HeadingLevel);
        Assert.Equal("Async", paragraph.FullText);
    }

    [Fact]
    public void Load_DocxExtension_StillLoadsAsDocx()
    {
        var docx = Path.Combine(Path.GetTempPath(), $"fluentdocx-route-{Guid.NewGuid():N}.docx");
        try
        {
            WordDocument.Create().AddParagraph("Docx body").SaveAs(docx);

            var loaded = WordDocument.Load(docx);

            Assert.Equal("Docx body", Assert.Single(loaded.Elements.OfType<WordParagraph>()).FullText);
        }
        finally
        {
            File.Delete(docx);
        }
    }

    [Fact]
    public void Load_UnrecognisedExtension_StillThrows()
    {
        var path = WriteFile("notes.rtf", "{\\rtf1 not really an rtf}");

        // Nothing routes it, so it reaches the DOCX loader and fails there — the same
        // failure it had before routing existed, not a new one.
        Assert.ThrowsAny<Exception>(() => WordDocument.Load(path));
    }

    [Fact]
    public void LoadHtml_StatesTheFormat_WhateverTheExtensionSays()
    {
        // LoadHtml reads the file as HTML; it does not route on the extension.
        var path = WriteFile("mislabelled.txt", "<h1>Still HTML</h1>");

        var doc = WordDocument.LoadHtml(path);

        Assert.Equal("Still HTML", Assert.Single(doc.Elements.OfType<WordParagraph>()).FullText);
    }

    [Fact]
    public void FromHtml_IsTheTextEntry_andLoadIsTheFileEntry()
    {
        // The two names cannot be merged: a path and a markup string are both a string,
        // and sniffing the content to tell them apart would be a silent fallback.
        var path = WriteFile("both.html", "<p>From a file</p>");

        Assert.Equal("From a file", Assert.Single(WordDocument.Load(path).Elements.OfType<WordParagraph>()).FullText);
        Assert.Equal("From a file", Assert.Single(WordDocument.FromHtml("<p>From a file</p>").Elements.OfType<WordParagraph>()).FullText);
    }
}