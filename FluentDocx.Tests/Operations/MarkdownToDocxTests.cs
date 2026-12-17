using FluentDocx.Model;
using FluentDocx.Operations;

namespace FluentDocx.Tests.Operations;

/// <summary>
/// FR-25 slice 5 — Markdown into the model, one test per row of the plan's §5.2 table, plus the
/// routing that gets here from a file. The acceptance is the same as the HTML importer's: the
/// markup maps, and whatever it holds that the model cannot carry is recorded rather than
/// thrown away silently.
/// </summary>
public class MarkdownToDocxTests
{
    private static readonly byte[] MinimalPng = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVQI12NgAAIABQAB" +
        "Nl7BcQAAAABJRU5ErkJggg==");

    #region Headings, paragraphs, rules

    [Fact]
    public void FromMarkdown_Headings_LandAtTheirLevel()
    {
        var doc = WordDocument.FromMarkdown("""
            # Title
            ### Sub
            ###### Deep
            """);

        var headings = doc.Elements.OfType<WordParagraph>()
            .Where(p => p.HeadingLevel is not null)
            .ToList();

        Assert.Equal([1, 3, 6], headings.Select(h => h.HeadingLevel));
        Assert.Equal(["Title", "Sub", "Deep"], headings.Select(h => h.FullText));
    }

    [Fact]
    public void FromMarkdown_Paragraphs_KeepTheirTextInOrder()
    {
        var doc = WordDocument.FromMarkdown("First\n\nSecond\n");

        Assert.Equal(["First", "Second"], doc.Elements.OfType<WordParagraph>().Select(p => p.FullText));
    }

    [Theory]
    [InlineData("---")]
    [InlineData("***")]
    [InlineData("___")]
    public void FromMarkdown_ThematicBreak_BecomesARule(string markup)
    {
        var doc = WordDocument.FromMarkdown($"above\n\n{markup}\n\nbelow\n");

        Assert.Single(doc.Elements.OfType<WordRule>());
        Assert.Equal(3, doc.Elements.Count);
    }

    #endregion

    #region Lists

    [Fact]
    public void FromMarkdown_Dashes_AreBullets()
    {
        var doc = WordDocument.FromMarkdown("- one\n- two\n");

        var items = doc.Elements.OfType<WordListItem>().ToList();

        Assert.Equal(["one", "two"], items.Select(i => i.FullText));
        Assert.All(items, item => Assert.False(item.IsNumbered));
    }

    [Fact]
    public void FromMarkdown_NumberedItems_AreNumbers()
    {
        var doc = WordDocument.FromMarkdown("1. first\n2. second\n");

        var items = doc.Elements.OfType<WordListItem>().ToList();

        Assert.Equal(["first", "second"], items.Select(i => i.FullText));
        Assert.All(items, item => Assert.True(item.IsNumbered));
    }

    [Fact]
    public void FromMarkdown_NestedList_LandsOneLevelDeeper()
    {
        var doc = WordDocument.FromMarkdown("""
            - one
              - two
                - three
            - four
            """);

        var items = doc.Elements.OfType<WordListItem>().ToList();

        Assert.Equal(["one", "two", "three", "four"], items.Select(i => i.FullText));
        Assert.Equal([0, 1, 2, 0], items.Select(i => i.IndentLevel));
    }

    [Fact]
    public void FromMarkdown_ListItems_KeepTheirRunsAndTheirText()
    {
        // Text and runs both: the outbound converters state Text, the runs carry the
        // formatting, and a list built through one route only would come back half-stated.
        var doc = WordDocument.FromMarkdown("- **bold** item\n");

        var item = Assert.Single(doc.Elements.OfType<WordListItem>());

        Assert.Equal("bold item", item.FullText);
        Assert.Equal(["bold", " item"], item.Runs.Select(r => r.Text).ToArray());
        Assert.Equal([true, null], item.Runs.Select(r => r.Bold).ToArray());
    }

    #endregion

    #region Blockquote

    [Fact]
    public void FromMarkdown_Blockquote_KeepsItsTextAndRecordsTheIndent()
    {
        var doc = WordDocument.FromMarkdown("> quoted\n\n> and more\n");

        Assert.Equal(["quoted", "and more"], doc.Elements.OfType<WordParagraph>().Select(p => p.FullText));
        Assert.Contains(doc.LoadIssues, issue => issue.StartsWith("markdown/quote:", StringComparison.Ordinal));
    }

    #endregion

    #region Code

    [Fact]
    public void FromMarkdown_FencedCode_KeepsItsWhitespaceAndStatesTheMonospaceFace()
    {
        var doc = WordDocument.FromMarkdown("```csharp\nvar x = 1;\n  var y = 2;\n```\n");

        var paragraph = Assert.Single(doc.Elements.OfType<WordParagraph>());

        Assert.Equal("var x = 1;\n  var y = 2;", paragraph.FullText);
        var run = Assert.Single(paragraph.Runs);
        Assert.Equal("Courier New", run.FontName);
    }

    [Fact]
    public void FromMarkdown_IndentedCode_IsAMonospaceParagraph()
    {
        var doc = WordDocument.FromMarkdown("    indented code\n");

        var paragraph = Assert.Single(doc.Elements.OfType<WordParagraph>());

        Assert.Equal("indented code", paragraph.FullText);
        Assert.Equal("Courier New", Assert.Single(paragraph.Runs).FontName);
    }

    [Fact]
    public void FromMarkdown_CodeSpan_IsAMonospaceRun()
    {
        var doc = WordDocument.FromMarkdown("a `code` b\n");

        var runs = Assert.Single(doc.Elements.OfType<WordParagraph>()).Runs;

        Assert.Equal(["a ", "code", " b"], runs.Select(r => r.Text).ToArray());
        Assert.Null(runs[0].FontName);
        Assert.Equal("Courier New", runs[1].FontName);
        Assert.Null(runs[2].FontName);
    }

    #endregion

    #region Tables

    [Fact]
    public void FromMarkdown_PipeTable_BecomesATableWithARepeatedHeader()
    {
        var doc = WordDocument.FromMarkdown("""
            | A | B |
            |---|---|
            | 1 | 2 |
            """);

        var table = Assert.Single(doc.Elements.OfType<WordTable>());

        Assert.Equal(2, table.Rows.Count);
        Assert.Equal(["A", "B"], table.Rows[0].Cells.Select(c => c.Text).ToArray());
        Assert.Equal(["1", "2"], table.Rows[1].Cells.Select(c => c.Text).ToArray());
        Assert.All(table.Rows[0].Cells, cell => Assert.True(cell.Bold));
        Assert.All(table.Rows[1].Cells, cell => Assert.False(cell.Bold));
    }

    [Fact]
    public void FromMarkdown_TableCellWithFormatting_StatesItsText()
    {
        // A cell carries one string in the model, so a formatted cell's markup is read for
        // its text and the formatting is not carried into the cell.
        var doc = WordDocument.FromMarkdown("""
            | A |
            |---|
            | **1** |
            """);

        var table = Assert.Single(doc.Elements.OfType<WordTable>());

        Assert.Equal("1", table.Rows[1].Cells[0].Text);
    }

    #endregion

    #region Emphasis, breaks, entities

    [Theory]
    [InlineData("*em*", true, null)]
    [InlineData("**strong**", null, true)]
    [InlineData("***both***", true, true)]
    public void FromMarkdown_Emphasis_StatesTheWeightAndTheSlant(string markup, bool? italic, bool? bold)
    {
        var doc = WordDocument.FromMarkdown($"{markup}\n");

        var run = Assert.Single(Assert.Single(doc.Elements.OfType<WordParagraph>()).Runs);

        Assert.Equal(markup.Trim('*', '~'), run.Text);
        Assert.Equal(italic, run.Italic);
        Assert.Equal(bold, run.Bold);
    }

    [Fact]
    public void FromMarkdown_Strikethrough_IsAStrike()
    {
        var doc = WordDocument.FromMarkdown("~~gone~~\n");

        var run = Assert.Single(Assert.Single(doc.Elements.OfType<WordParagraph>()).Runs);

        Assert.Equal("gone", run.Text);
        Assert.Equal(true, run.Strike);
    }

    [Fact]
    public void FromMarkdown_HardBreak_IsANewline()
    {
        var doc = WordDocument.FromMarkdown("one\\\ntwo\n");

        Assert.Equal("one\ntwo", Assert.Single(doc.Elements.OfType<WordParagraph>()).FullText);
    }

    [Fact]
    public void FromMarkdown_SoftBreak_IsASpace()
    {
        // A soft break is a wrap in the source, and a wrap is what the renderer re-flows.
        var doc = WordDocument.FromMarkdown("one\ntwo\n");

        var paragraph = Assert.Single(doc.Elements.OfType<WordParagraph>());

        Assert.Equal("one two", paragraph.FullText);
        Assert.Equal(["one", " ", "two"], paragraph.Runs.Select(r => r.Text).ToArray());
    }

    [Theory]
    [InlineData("&amp;", "&")]
    [InlineData("&lt;", "<")]
    [InlineData("&gt;", ">")]
    [InlineData("&quot;", "\"")]
    public void FromMarkdown_HtmlEntity_IsTheCharacterItNames(string entity, string expected)
    {
        var doc = WordDocument.FromMarkdown($"a {entity} b\n");

        Assert.Equal($"a {expected} b", Assert.Single(doc.Elements.OfType<WordParagraph>()).FullText);
    }

    #endregion

    #region Links and images

    [Fact]
    public void FromMarkdown_Link_CarriesItsUrlOnItsRun()
    {
        var doc = WordDocument.FromMarkdown("[text](https://example.com)\n");

        var run = Assert.Single(Assert.Single(doc.Elements.OfType<WordParagraph>()).Runs);

        Assert.Equal("text", run.Text);
        Assert.Equal("https://example.com", run.HyperlinkUrl);
    }

    [Fact]
    public void FromMarkdown_JavascriptLink_BecomesItsTextWithNoAnchor()
    {
        var doc = WordDocument.FromMarkdown("[text](javascript:alert(1))\n");

        var run = Assert.Single(Assert.Single(doc.Elements.OfType<WordParagraph>()).Runs);

        Assert.Equal("text", run.Text);
        Assert.Null(run.HyperlinkUrl);
    }

    [Fact]
    public void FromMarkdown_Autolink_IsATargetAndItsOwnText()
    {
        var doc = WordDocument.FromMarkdown("<https://example.com>\n");

        var run = Assert.Single(Assert.Single(doc.Elements.OfType<WordParagraph>()).Runs);

        // The angle brackets were the whole markup, so the target is the only text there is.
        Assert.Equal("https://example.com", run.Text);
        Assert.Equal("https://example.com", run.HyperlinkUrl);
    }

    [Fact]
    public void FromMarkdown_ImageByName_IsAddedAfterTheParagraphThatNamedIt()
    {
        var folder = Path.Combine(Path.GetTempPath(), $"fluentdocx-md-{Guid.NewGuid():N}");
        Directory.CreateDirectory(folder);
        try
        {
            File.WriteAllBytes(Path.Combine(folder, "logo.png"), MinimalPng);
            var path = Path.Combine(folder, "page.md");
            File.WriteAllText(path, "See:\n\n![logo](logo.png)\n");

            var doc = WordDocument.LoadMarkdown(path);

            var image = Assert.Single(doc.Elements.OfType<WordImage>());
            Assert.Equal(MinimalPng, image.Data);
            Assert.Equal("png", image.Format);
            Assert.Equal(2, doc.Elements.Count);
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }

    [Fact]
    public void FromMarkdown_ImageByDataUri_ComesBackWithItsBytes()
    {
        var doc = WordDocument.FromMarkdown($"![logo](data:image/png;base64,{Convert.ToBase64String(MinimalPng)})\n");

        var image = Assert.Single(doc.Elements.OfType<WordImage>());

        Assert.Equal(MinimalPng, image.Data);
    }

    [Fact]
    public void FromMarkdown_ImageByRefusedSource_IsRecordedAndAddsNothing()
    {
        var doc = WordDocument.FromMarkdown("""
            ![a](https://example.com/a.png)
            ![b](/absolute/a.png)
            ![c](../../etc/passwd)
            ![d](logo.png)
            """);

        Assert.Empty(doc.Elements.OfType<WordImage>());
        Assert.Equal(4, doc.LoadIssues.Count(issue => issue.StartsWith("markdown/img:", StringComparison.Ordinal)));
    }

    [Fact]
    public void FromMarkdown_RelativeImageWithNoFolder_IsRecorded()
    {
        var doc = WordDocument.FromMarkdown("![logo](logo.png)\n");

        Assert.Empty(doc.Elements.OfType<WordImage>());
        Assert.Contains(doc.LoadIssues, issue => issue.Contains("no folder", StringComparison.Ordinal));
    }

    #endregion

    #region Raw HTML

    [Fact]
    public void FromMarkdown_RawHtmlBlock_IsRecordedAndSkipped()
    {
        var doc = WordDocument.FromMarkdown("<div>raw</div>\n\ntext\n");

        Assert.Equal(["text"], doc.Elements.OfType<WordParagraph>().Select(p => p.FullText));
        Assert.Contains(doc.LoadIssues, issue => issue.StartsWith("markdown/html:", StringComparison.Ordinal));
    }

    #endregion

    #region Entry points

    [Fact]
    public void LoadMarkdown_StatesTheFormatWhateverTheFileNameSays()
    {
        var folder = Path.Combine(Path.GetTempPath(), $"fluentdocx-md-{Guid.NewGuid():N}");
        Directory.CreateDirectory(folder);
        try
        {
            // Named .txt: the format is stated by the method's name, not read off the
            // extension, so this still imports as Markdown.
            var path = Path.Combine(folder, "page.txt");
            File.WriteAllText(path, "# Title\n\n- one\n");

            var doc = WordDocument.LoadMarkdown(path);

            Assert.Equal("Title", Assert.Single(doc.Elements.OfType<WordParagraph>()).FullText);
            Assert.Equal("one", Assert.Single(doc.Elements.OfType<WordListItem>()).FullText);
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }

    [Fact]
    public void LoadMarkdownFromStream_KeepsTheCallersStreamOpen()
    {
        using var stream = new MemoryStream(System.Text.Encoding.UTF8.GetBytes("# Title\n"));

        var doc = WordDocument.LoadMarkdown(stream);

        Assert.Equal("Title", Assert.Single(doc.Elements.OfType<WordParagraph>()).FullText);
        Assert.Equal(8L, stream.Length);
    }

    [Fact]
    public void FromMarkdown_Nulls_AreRefused()
    {
        Assert.Throws<ArgumentNullException>(() => WordDocument.FromMarkdown(null!));
        Assert.Throws<ArgumentNullException>(() => WordDocument.LoadMarkdown((Stream)null!));
    }

    #endregion

    #region A review found these — the losses were silent

    [Fact]
    public void FromMarkdown_LooseListItem_KeepsEveryBlockOfTheItem()
    {
        // A blank line makes the item loose, and a loose item holds two blocks. One list item
        // is one paragraph in the model, so the break between them is a line break.
        var doc = WordDocument.FromMarkdown("- first\n\n  second\n");

        var item = Assert.Single(doc.Elements.OfType<WordListItem>());
        Assert.Equal("first\nsecond", item.FullText);
        Assert.Empty(doc.LoadIssues);
    }

    [Fact]
    public void FromMarkdown_CodeBlockInsideListItem_IsReadAsMonospace()
    {
        var doc = WordDocument.FromMarkdown("- text\n\n  ```\n  var x = 1;\n  ```\n");

        var item = Assert.Single(doc.Elements.OfType<WordListItem>());
        Assert.Contains("var x = 1;", item.FullText, StringComparison.Ordinal);
        Assert.Equal("Courier New", item.Runs[^1].FontName);
    }

    [Theory]
    // A table inside an item has nowhere to sit — a list item is one paragraph — and raw HTML
    // and a thematic break are leaf blocks stating no inline content, so read as text they
    // would have been dropped without a word. All three are named.
    [InlineData("- text\n\n  | a | b |\n  |---|---|\n  | 1 | 2 |\n", "Table")]
    [InlineData("- text\n\n  <!-- note -->\n", "HtmlBlock")]
    [InlineData("- text\n\n  ---\n", "ThematicBreakBlock")]
    public void FromMarkdown_UnmappableBlockInsideListItem_IsRecorded(string markup, string kind)
    {
        var doc = WordDocument.FromMarkdown(markup);

        Assert.Single(doc.Elements.OfType<WordListItem>());
        Assert.Contains(doc.LoadIssues, issue => issue.Contains(kind, StringComparison.Ordinal));
    }

    [Fact]
    public void FromMarkdown_ListItemHoldingOnlyASublist_DoesNotRepeatTheSublistsWords()
    {
        // The parent states nothing of its own; reading down into the nested list would have
        // written "sub" as the parent's text as well, so it came out twice.
        var doc = WordDocument.FromMarkdown("-   - sub\n- top\n");

        Assert.Equal(["", "sub", "top"], doc.Elements.OfType<WordListItem>().Select(item => item.FullText).ToArray());
        Assert.Equal([0, 1, 0], doc.Elements.OfType<WordListItem>().Select(item => item.IndentLevel).ToArray());
    }

    [Fact]
    public void FromMarkdown_TableCell_KeepsItsRuns()
    {
        // A cell's runs are what the serializer writes when its elements are populated, so a
        // link's target and a span's weight survive into the cell.
        var doc = WordDocument.FromMarkdown("| a | b |\n|---|---|\n| [x](https://e.com) | `c` |\n");

        var cell = doc.Elements.OfType<WordTable>().Single().Rows[1].Cells[0];
        var paragraph = Assert.Single(cell.Elements.OfType<WordParagraph>());

        Assert.Equal("x", paragraph.FullText);
        Assert.Equal("https://e.com", paragraph.Runs[0].HyperlinkUrl);
        Assert.Equal("Courier New", doc.Elements.OfType<WordTable>().Single().Rows[1].Cells[1].Elements
            .OfType<WordParagraph>().Single().Runs[0].FontName);
    }

    [Fact]
    public void FromMarkdown_ImageInATableCell_FollowsTheTable()
    {
        // shortcut: a cell's picture cannot be written inside the cell — ToCellImage is a
        // placeholder — so it follows the table rather than landing ahead of it.
        var doc = WordDocument.FromMarkdown("| a |\n|---|\n| ![logo](data:image/png;base64,"
            + Convert.ToBase64String(MinimalPng) + ") |\n");

        var kinds = doc.Elements.Select(element => element.GetType()).ToArray();

        // The table comes first, the picture after it — not the other way round.
        Assert.Equal([typeof(WordTable), typeof(WordImage)], kinds);
        Assert.Equal(MinimalPng, Assert.Single(doc.Elements.OfType<WordImage>()).Data);
    }

    [Fact]
    public void FromMarkdown_HighlightOutsideTheEnumeration_StatesNothing()
    {
        // Enum.TryParse reads "1" as a member's number and "Black,White" as a combination of
        // two. Neither is a highlight, so neither is one.
        Assert.False(ImportMapping.TryHighlight("1", out _));
        Assert.False(ImportMapping.TryHighlight("Black,White", out _));
        Assert.False(ImportMapping.TryHighlight("   ", out _));
        Assert.True(ImportMapping.TryHighlight(" yellow ", out var highlight));
        Assert.Equal(WordHighlight.Yellow, highlight);
    }

    [Fact]
    public void TryReadImageData_LeadingWhitespace_ResolvesTheSameSrcItClassified()
    {
        // The classification trimmed the src and the path was built from the untrimmed one, so
        // the file was reported missing.
        var folder = Path.Combine(Path.GetTempPath(), $"fluentdocx-trim-{Guid.NewGuid():N}");
        Directory.CreateDirectory(folder);
        try
        {
            File.WriteAllBytes(Path.Combine(folder, "logo.png"), MinimalPng);

            Assert.True(ImportMapping.TryReadImageData("  logo.png", folder, out var data, out _));
            Assert.Equal(MinimalPng, data);
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }

    #endregion
}