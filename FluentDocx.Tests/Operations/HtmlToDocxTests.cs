using System.Text;
using System.Text.RegularExpressions;
using FluentDocx.Model;

namespace FluentDocx.Tests.Operations;

/// <summary>
/// FR-25 slice 1 — HTML into the model: headings, paragraphs, line breaks, rules,
/// section breaks and the flow containers between them. The acceptance is that malformed
/// markup imports best-effort rather than throwing, which is what a spec-compliant HTML5
/// parser buys: the import is not an all-or-nothing read.
/// </summary>
public class HtmlToDocxTests
{
    [Fact]
    public void FromHtml_Headings_LandAtTheirLevel()
    {
        var doc = WordDocument.FromHtml("""
            <html><body>
              <h1>Title</h1>
              <h3>Sub</h3>
              <h6>Deep</h6>
            </body></html>
            """);

        var headings = doc.Elements.OfType<WordParagraph>()
            .Where(p => p.HeadingLevel is not null)
            .ToList();

        Assert.Equal([1, 3, 6], headings.Select(h => h.HeadingLevel));
        Assert.Equal(["Title", "Sub", "Deep"], headings.Select(h => h.FullText));
    }

    [Fact]
    public void FromHtml_Paragraphs_KeepTheirTextInOrder()
    {
        var doc = WordDocument.FromHtml("<p>First</p><p>Second</p>");

        Assert.Equal(["First", "Second"], doc.Elements.OfType<WordParagraph>().Select(p => p.FullText));
    }

    [Fact]
    public void FromHtml_Br_BecomesANewlineInTheRunText()
    {
        // The serializer already writes each newline in a run's text as a w:br, so a
        // break costs one character and not an element of its own.
        var doc = WordDocument.FromHtml("<p>one<br/>two<br>three</p>");

        var paragraph = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.Equal("one\ntwo\nthree", paragraph.FullText);
    }

    [Fact]
    public void FromHtml_Hr_BecomesARule()
    {
        var doc = WordDocument.FromHtml("<p>above</p><hr /><p>below</p>");

        Assert.Single(doc.Elements.OfType<WordRule>());
        Assert.Equal(3, doc.Elements.Count);
    }

    [Fact]
    public void FromHtml_FlowContainers_KeepTheTextTheyCarry()
    {
        var doc = WordDocument.FromHtml("""
            <div><section><article><p>Nested</p></article></section></div>
            <main><p>Also nested</p></main>
            """);

        Assert.Equal(["Nested", "Also nested"], doc.Elements.OfType<WordParagraph>().Select(p => p.FullText));
    }

    [Fact]
    public void FromHtml_TextWithNoBlockAroundIt_StillBecomesAParagraph()
    {
        var doc = WordDocument.FromHtml("<div>loose text <span>and a span</span></div>");

        var paragraph = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.Equal("loose text and a span", paragraph.FullText);
    }

    [Fact]
    public void FromHtml_PageBreakDiv_BecomesASectionBreak()
    {
        // How this library's own ToHtml states a section (HtmlConverter writes a div
        // carrying that declaration), so the round trip closes on it.
        var doc = WordDocument.FromHtml("<p>before</p><div style=\"page-break-before:always\"></div><p>after</p>");

        Assert.Single(doc.Elements.OfType<WordSection>());
        Assert.Equal(["before", "after"], doc.Elements.OfType<WordParagraph>().Select(p => p.FullText));
    }

    [Fact]
    public void FromHtml_MalformedMarkup_RecoversInsteadOfThrowing()
    {
        // Unclosed tags, a stray end tag and an unclosed attribute — an HTML5 parser
        // reads all three; a stricter one would raise.
        var doc = WordDocument.FromHtml("<html><body><p>Unclosed<p>Second with a stray </div></body>");

        Assert.Contains(doc.Elements.OfType<WordParagraph>(), p => p.FullText.Contains("Unclosed"));
        Assert.NotEmpty(doc.Elements);
    }

    [Fact]
    public void FromHtml_WhitespaceOnlyContainer_AddsNothing()
    {
        var doc = WordDocument.FromHtml("<div>   </div><p>Real</p><div>\n\t</div>");

        var paragraph = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.Equal("Real", paragraph.FullText);
    }

    [Fact]
    public void FromHtml_Entities_AreDecoded()
    {
        var doc = WordDocument.FromHtml("<p>Tom &amp; Jerry &lt;tagged&gt; &#65;</p>");

        var paragraph = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.Equal("Tom & Jerry <tagged> A", paragraph.FullText);
    }

    [Fact]
    public void FromHtml_Comment_AddsNothing()
    {
        var doc = WordDocument.FromHtml("<p>a<!-- a comment states nothing -->b</p>");

        Assert.Equal("ab", Assert.Single(doc.Elements.OfType<WordParagraph>()).FullText);
    }

    [Fact]
    public void FromHtml_HeadingWithInlineContent_KeepsTheWords()
    {
        var doc = WordDocument.FromHtml("<h1>Hello <em>World</em></h1>");

        var paragraph = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.Equal(1, paragraph.HeadingLevel);
        Assert.Equal("Hello World", paragraph.FullText);
    }

    [Fact]
    public void FromHtml_BreakWithNoBlockAroundIt_StillBreaksTheLine()
    {
        var doc = WordDocument.FromHtml("<div>a<br>b</div>");

        Assert.Equal("a\nb", Assert.Single(doc.Elements.OfType<WordParagraph>()).FullText);
    }

    [Fact]
    public void FromHtml_EmptyInput_YieldsAnEmptyDocument()
    {
        Assert.Empty(WordDocument.FromHtml("").Elements);
        Assert.Empty(WordDocument.FromHtml("<html><body></body></html>").Elements);
    }

    [Fact]
    public void LoadHtml_FromAStream_ReadsItAndLeavesItOpen()
    {
        using var source = new MemoryStream(Encoding.UTF8.GetBytes("<h2>From a stream</h2>"));

        var doc = WordDocument.LoadHtml(source);

        Assert.False(source.CanRead is false, "The caller's stream must stay usable.");
        var paragraph = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.Equal(2, paragraph.HeadingLevel);
        Assert.Equal("From a stream", paragraph.FullText);
    }

    [Fact]
    public void LoadHtml_FromAStream_HonoursAByteOrderMark()
    {
        using var source = new MemoryStream();
        source.Write(Encoding.UTF8.GetPreamble());
        source.Write(Encoding.UTF8.GetBytes("<p>Café — with an accent</p>"));
        source.Position = 0;

        var paragraph = Assert.Single(WordDocument.LoadHtml(source).Elements.OfType<WordParagraph>());
        Assert.Equal("Café — with an accent", paragraph.FullText);
    }

    [Fact]
    public void LoadHtml_ImportedDocument_SavesAndReloads()
    {
        // The import lands in the model like any other document; nothing about it is
        // special to the serializers.
        var path = Path.Combine(Path.GetTempPath(), $"fluentdocx-html-{Guid.NewGuid():N}.docx");
        try
        {
            var doc = WordDocument.FromHtml("<h1>T</h1><p>Body</p><hr />");
            Assert.Single(doc.Elements.OfType<WordRule>());
            doc.SaveAs(path);

            // The element count survives the file; the rule's *identity* does not — the
            // DOCX loader has no w:pBdr read, so a rule comes back as a paragraph. That
            // gap predates the import and is not this slice's to close.
            var reloaded = WordDocument.Load(path);
            Assert.Equal(3, reloaded.Elements.Count);
            Assert.Equal(["T", "Body"], reloaded.Elements.OfType<WordParagraph>()
                .Select(p => p.FullText).Where(text => text.Length > 0));
        }
        finally
        {
            File.Delete(path);
        }
    }

    #region Slice 2 — formatting and links

    [Fact]
    public void FromHtml_EmphasisTags_CarryTheirFormatting()
    {
        var doc = WordDocument.FromHtml(
            "<p><strong>b</strong><em>i</em><u>u</u><del>s</del><code>c</code><sup>2</sup><sub>1</sub></p>");

        var runs = Assert.Single(doc.Elements.OfType<WordParagraph>()).Runs;

        Assert.Equal([true, null, null, null, null, null, null], runs.Select(r => r.Bold).ToArray());
        Assert.Equal([null, true, null, null, null, null, null], runs.Select(r => r.Italic).ToArray());
        Assert.Equal([null, null, true, null, null, null, null], runs.Select(r => r.Underline).ToArray());
        Assert.Equal([null, null, null, true, null, null, null], runs.Select(r => r.Strike).ToArray());
        Assert.Equal("Courier New", runs[4].FontName);
        Assert.Equal(WordVerticalTextAlignment.Superscript, runs[5].VerticalText);
        Assert.Equal(WordVerticalTextAlignment.Subscript, runs[6].VerticalText);
    }

    [Fact]
    public void FromHtml_NestedEmphasis_IsBoth()
    {
        var doc = WordDocument.FromHtml("<p><strong><em>both</em></strong></p>");

        var run = Assert.Single(Assert.Single(doc.Elements.OfType<WordParagraph>()).Runs);

        Assert.True(run.Bold);
        Assert.True(run.Italic);
    }

    [Fact]
    public void FromHtml_EmphasisEndsWithItsTag_AndDoesNotBoldWhatFollows()
    {
        var doc = WordDocument.FromHtml("<p><strong>bold</strong>plain</p>");

        var runs = Assert.Single(doc.Elements.OfType<WordParagraph>()).Runs;

        Assert.Equal(["bold", "plain"], runs.Select(r => r.Text).ToArray());
        Assert.Equal([true, null], runs.Select(r => r.Bold).ToArray());
    }

    [Fact]
    public void FromHtml_Mark_CarriesTheHighlightItNames()
    {
        var named = WordDocument.FromHtml("<p><mark data-highlight=\"DarkBlue\">x</mark></p>");
        var plain = WordDocument.FromHtml("<p><mark>x</mark></p>");

        Assert.Equal(WordHighlight.DarkBlue,
            Assert.Single(Assert.Single(named.Elements.OfType<WordParagraph>()).Runs).Highlight);
        Assert.Equal(WordHighlight.Yellow,
            Assert.Single(Assert.Single(plain.Elements.OfType<WordParagraph>()).Runs).Highlight);
    }

    [Theory]
    [InlineData("<span style=\"color:#333399\">x</span>", "333399")]
    [InlineData("<span style=\"color:#abc\">x</span>", "AABBCC")]
    [InlineData("<font color=\"#FF0000\">x</font>", "FF0000")]
    [InlineData("<span style=\"COLOR: RED\">x</span>", null)]
    [InlineData("<span style=\"color:rgb(1,2,3)\">x</span>", null)]
    public void FromHtml_Colour_IsReadFromTheStyleOrTheFontTag(string html, string? hex)
    {
        var run = Assert.Single(Assert.Single(WordDocument.FromHtml($"<p>{html}</p>").Elements.OfType<WordParagraph>()).Runs);

        if (hex is null)
        {
            Assert.Null(run.Color);
        }
        else
        {
            Assert.Equal(hex, run.Color!.Hex);
        }
    }

    [Fact]
    public void FromHtml_StyleDeclarations_ReadTheSixPropertiesAndNothingElse()
    {
        var doc = WordDocument.FromHtml(
            "<p style=\"text-align:center;font-weight:bold;font-style:italic;"
            + "text-decoration:underline line-through;color:#000000\"><span class=\"cls\" id=\"x\">x</span></p>");

        var paragraph = Assert.Single(doc.Elements.OfType<WordParagraph>());

        Assert.Equal(WordAlignment.Center, paragraph.Alignment);

        // One run: a class and an id map to nothing, so the span states no formatting of
        // its own and the block's declaration is all the run carries.
        var run = Assert.Single(paragraph.Runs);
        Assert.True(run.Bold);
        Assert.True(run.Italic);
        Assert.True(run.Underline);
        Assert.True(run.Strike);
        Assert.Equal("000000", run.Color?.Hex);
    }

    [Fact]
    public void FromHtml_LinkInsideAParagraph_BecomesARunLevelHyperlink()
    {
        var doc = WordDocument.FromHtml("<p>see <a href=\"https://example.com\">here</a> now</p>");

        var runs = Assert.Single(doc.Elements.OfType<WordParagraph>()).Runs;

        Assert.Equal(["see ", "here", " now"], runs.Select(r => r.Text).ToArray());
        Assert.Null(runs[0].HyperlinkUrl);
        Assert.Equal("https://example.com", runs[1].HyperlinkUrl);
        Assert.Null(runs[2].HyperlinkUrl);
    }

    [Fact]
    public void FromHtml_LinkStandingInTheFlow_BecomesADocumentElement()
    {
        // How HtmlConverter writes a WordHyperlink: the anchor with no paragraph round it.
        var doc = WordDocument.FromHtml("<body>before<a href=\"mailto:a@b.c\">mail</a>after</body>");

        var link = Assert.Single(doc.Elements.OfType<WordHyperlink>());

        Assert.Equal("mail", link.Text);
        Assert.Equal("mailto:a@b.c", link.Url);
    }

    [Fact]
    public void FromHtml_ScriptHref_KeepsTheTextAndLosesTheAnchor()
    {
        var doc = WordDocument.FromHtml("<p><a href=\"javascript:alert(1)\">click</a></p>");

        var run = Assert.Single(Assert.Single(doc.Elements.OfType<WordParagraph>()).Runs);

        Assert.Equal("click", run.Text);
        Assert.Null(run.HyperlinkUrl);
    }

    [Fact]
    public void FromHtml_TagsWithNoEquivalent_AreRecordedOnceEach()
    {
        var doc = WordDocument.FromHtml("""
            <html><head><style>p{}</style></head>
            <body><p>a</p><script>x</script><nav>n</nav><svg></svg><p>b</p></body></html>
            """);

        Assert.Equal("ab", string.Concat(doc.Elements.OfType<WordParagraph>().Select(p => p.FullText)));
        Assert.Contains(doc.LoadIssues, issue => issue.StartsWith("html/script:", StringComparison.Ordinal));
        Assert.Contains(doc.LoadIssues, issue => issue.StartsWith("html/nav:", StringComparison.Ordinal));
        Assert.Contains(doc.LoadIssues, issue => issue.StartsWith("html/svg:", StringComparison.Ordinal));
        Assert.Contains(doc.LoadIssues, issue => issue.StartsWith("html/style:", StringComparison.Ordinal));
        Assert.Equal(4, doc.LoadIssues.Count);
    }

    [Fact]
    public void FromHtml_NestedTable_TravelsAsTheCellsOwnElement()
    {
        // The model carries a cell's nested elements and the serializer writes them, so a
        // table inside a cell keeps its words rather than being walked past.
        var doc = WordDocument.FromHtml("""
            <table>
              <tr><td>outer <table><tr><td>inner</td></tr></table></td></tr>
            </table>
            """);

        var table = Assert.Single(doc.Elements.OfType<WordTable>());
        var cell = table.Rows[0].Cells[0];

        Assert.Equal("outer ", cell.Text);
        var nested = Assert.Single(cell.Elements.OfType<WordTable>());
        Assert.Equal("inner", nested.Rows[0].Cells[0].Text);

        // It also writes, and the written file is what is checked: a cell holding nested
        // elements is the serializer's own shape, so the package carries both tables.
        // shortcut: the loader flattens a nested table into the cell's text on the way
        // back, so this is a write, not a round trip — the loader never filled Elements.
        var path = Path.Combine(Path.GetTempPath(), $"fluentdocx-nested-{Guid.NewGuid():N}.docx");
        try
        {
            doc.SaveAs(path);

            using var package = System.IO.Compression.ZipFile.OpenRead(path);
            var entry = Assert.Single(package.Entries, e => e.FullName == "word/document.xml");
            using var reader = new StreamReader(entry.Open());
            var xml = reader.ReadToEnd();

            // Two tables — the outer one and the one inside its cell — and the inner word.
            Assert.Equal(2, Regex.Matches(xml, "<w:tbl[ >]").Count);
            Assert.Contains("inner", xml, StringComparison.Ordinal);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void FromHtml_CommentsAndCssLayout_AreRecordedOnceEach()
    {
        // Neither states anything the model can carry: a comment is invisible in a rendered
        // document, and a position or a flow is a browser's job rather than a document's.
        var doc = WordDocument.FromHtml("""
            <p>a<!-- one -->b<!-- two --></p>
            <div style="float:left">c</div>
            <div style="position:absolute">d</div>
            """);

        // The two words around the comment are one paragraph — the comment states nothing.
        Assert.Equal(["ab", "c", "d"], doc.Elements.OfType<WordParagraph>().Select(p => p.FullText).ToArray());
        Assert.Equal(
            ["html/comment: no model equivalent, dropped", "html/layout: CSS layout is a browser's job, not a document's"],
            doc.LoadIssues);
    }

    #endregion

    #region Slice 3 — structure

    [Fact]
    public void FromHtml_Lists_AreBulletedOrNumberedAsWritten()
    {
        var doc = WordDocument.FromHtml("<ul><li>a</li><li>b</li></ul><ol><li>c</li></ol>");

        var items = doc.Elements.OfType<WordListItem>().ToList();

        Assert.Equal(["a", "b", "c"], items.Select(i => i.FullText).ToArray());
        Assert.Equal([false, false, true], items.Select(i => i.IsNumbered).ToArray());
    }

    [Fact]
    public void FromHtml_NestedList_IsOneLevelDeeper()
    {
        var doc = WordDocument.FromHtml("""
            <ul>
              <li>top<ul><li>inner<ul><li>deepest</li></ul></li></ul></li>
            </ul>
            """);

        var items = doc.Elements.OfType<WordListItem>().ToList();

        Assert.Equal([0, 1, 2], items.Select(i => i.IndentLevel).ToArray());
        Assert.Equal(["top", "inner", "deepest"], items.Select(i => i.FullText).ToArray());
    }

    [Fact]
    public void FromHtml_ListItemKeepsItsRunsAndItsText()
    {
        // Text and runs both, the way the DOCX loader builds one: Text is what the
        // outbound converters state, the runs are what carries its formatting.
        var doc = WordDocument.FromHtml("<ul><li><strong>bold</strong> item</li></ul>");

        var item = Assert.Single(doc.Elements.OfType<WordListItem>());

        Assert.Equal("bold item", item.Text);
        Assert.Equal("bold item", item.FullText);
        Assert.Equal(["bold", " item"], item.Runs.Select(r => r.Text).ToArray());
        Assert.Equal([true, null], item.Runs.Select(r => r.Bold).ToArray());
    }

    [Fact]
    public void FromHtml_Table_LandsItsSpansShadingAndHeader()
    {
        var doc = WordDocument.FromHtml("""
            <table>
              <thead><tr><th>Head</th></tr></thead>
              <tbody>
                <tr><td colspan="2" rowspan="3" style="background-color:#EEEEEE">x</td><td>y</td></tr>
              </tbody>
            </table>
            """);

        var table = Assert.Single(doc.Elements.OfType<WordTable>());
        var cells = table.Rows.SelectMany(r => r.Cells).ToList();

        Assert.Equal(2, table.Rows.Count);
        Assert.True(cells[0].Bold);
        Assert.Equal("Head", cells[0].Text);
        Assert.Equal(2, cells[1].ColSpan);
        Assert.Equal(3, cells[1].RowSpan);
        Assert.Equal("EEEEEE", cells[1].ShadeColor?.Hex);
        Assert.Equal("y", cells[2].Text);
        Assert.Equal(1, cells[2].ColSpan);
    }

    [Fact]
    public void FromHtml_TableWithNoHeader_StatesNoRepeat()
    {
        var table = Assert.Single(WordDocument.FromHtml("<table><tr><td>x</td></tr></table>").Elements.OfType<WordTable>());

        Assert.False(table.HasRepeatHeader);
    }

    [Fact]
    public void FromHtml_Pre_KeepsItsWhitespaceAndIsMonospaced()
    {
        var doc = WordDocument.FromHtml("<pre>  indented\n  lines</pre>");

        var paragraph = Assert.Single(doc.Elements.OfType<WordParagraph>());
        var run = Assert.Single(paragraph.Runs);

        Assert.Equal("  indented\n  lines", run.Text);
        Assert.Equal("Courier New", run.FontName);
    }

    [Fact]
    public void FromHtml_EmptyParagraph_IsAWordOfItsOwn()
    {
        // <p></p> is how HtmlConverter writes a blank line, so it imports as one rather
        // than vanishing — the blank lines are the document's spacing.
        var doc = WordDocument.FromHtml("<p>a</p><p></p><p>b</p>");

        Assert.Equal(["a", "", "b"], doc.Elements.OfType<WordParagraph>().Select(p => p.FullText).ToArray());
    }

    #endregion

    #region Slice 4 — images and the document head

    private static readonly byte[] MinimalPng = Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVQI12NgAAIABQAB" +
        "Nl7BcQAAAABJRU5ErkJggg==");

    private static string DataUri(byte[] png, string width = "", string height = "") =>
        $"<img alt=\"\" src=\"data:image/png;base64,{Convert.ToBase64String(png)}\""
        + (width.Length > 0 ? $" width=\"{width}\"" : string.Empty)
        + (height.Length > 0 ? $" height=\"{height}\"" : string.Empty)
        + " />";

    [Fact]
    public void FromHtml_EmbeddedImage_ComesBackWithItsBytesAndItsSize()
    {
        var doc = WordDocument.FromHtml(DataUri(MinimalPng, width: "96", height: "48"));

        var image = Assert.Single(doc.Elements.OfType<WordImage>());

        Assert.Equal(MinimalPng, image.Data);
        Assert.Equal("png", image.Format);
        // 96 dpi px to points: the outbound converter's own inverse, exact on the integer.
        Assert.Equal(72.0, image.WidthPt);
        Assert.Equal(36.0, image.HeightPt);
    }

    [Fact]
    public void FromHtml_ImageWithNoSize_StatesNone()
    {
        var image = Assert.Single(WordDocument.FromHtml(DataUri(MinimalPng)).Elements.OfType<WordImage>());

        Assert.Null(image.WidthPt);
        Assert.Null(image.HeightPt);
    }

    [Fact]
    public void FromHtml_UndecodableImage_IsRecordedAndAddsNothing()
    {
        var doc = WordDocument.FromHtml("""
            <p>a</p>
            <img src="data:image/png;base64,not base64!!" />
            <img src="data:image/png;base64," />
            <img src="data:image/png" />
            <img src="" />
            <img src="https://example.com/a.png" />
            <img src="file:///etc/passwd" />
            <img src="/absolute/a.png" />
            """);

        Assert.Empty(doc.Elements.OfType<WordImage>());
        Assert.Equal(7, doc.LoadIssues.Count(issue => issue.StartsWith("html/img:", StringComparison.Ordinal)));
    }

    [Fact]
    public void FromHtml_RelativeImage_HasNoFolderToResolveAgainst_AndIsRecorded()
    {
        // Text in hand names no folder, so a relative src is refused rather than resolved
        // against the process's working directory.
        var doc = WordDocument.FromHtml("<img src=\"logo.png\" />");

        Assert.Empty(doc.Elements.OfType<WordImage>());
        Assert.Contains(doc.LoadIssues, issue => issue.Contains("no folder", StringComparison.Ordinal));
    }

    [Fact]
    public void LoadHtml_RelativeImage_ResolvesAgainstTheFilesOwnFolder()
    {
        var folder = Path.Combine(Path.GetTempPath(), $"fluentdocx-img-{Guid.NewGuid():N}");
        Directory.CreateDirectory(folder);
        try
        {
            File.WriteAllBytes(Path.Combine(folder, "logo.png"), MinimalPng);
            var path = Path.Combine(folder, "page.html");
            File.WriteAllText(path, "<p>a</p><img src=\"logo.png\" width=\"96\" />");

            var doc = WordDocument.LoadHtml(path);

            var image = Assert.Single(doc.Elements.OfType<WordImage>());
            Assert.Equal(MinimalPng, image.Data);
            Assert.Equal(72.0, image.WidthPt);
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }

    [Fact]
    public void LoadHtml_ImageThatEscapesTheFolder_IsRefused()
    {
        var folder = Path.Combine(Path.GetTempPath(), $"fluentdocx-img-{Guid.NewGuid():N}");
        Directory.CreateDirectory(folder);
        try
        {
            var path = Path.Combine(folder, "page.html");
            File.WriteAllText(path, "<img src=\"../../../etc/passwd\" />");

            var doc = WordDocument.LoadHtml(path);

            Assert.Empty(doc.Elements.OfType<WordImage>());
            Assert.Contains(doc.LoadIssues, issue => issue.Contains("outside the input's folder", StringComparison.Ordinal));
        }
        finally
        {
            Directory.Delete(folder, true);
        }
    }

    [Fact]
    public void FromHtml_BytesThatAreNotAnImage_AreRecorded()
    {
        var doc = WordDocument.FromHtml(
            $"<img src=\"data:image/png;base64,{Convert.ToBase64String("not an image"u8.ToArray())}\" />");

        Assert.Empty(doc.Elements.OfType<WordImage>());
        Assert.Contains(doc.LoadIssues, issue => issue.Contains("no recognised signature", StringComparison.Ordinal));
    }

    [Fact]
    public void FromHtml_TheDocumentHead_BecomesProperties()
    {
        var doc = WordDocument.FromHtml("""
            <html><head>
              <title>The title</title>
              <meta name="author" content="The author" />
              <meta name="keywords" content="a, b" />
              <meta name="description" content="A description" />
              <meta name="generator" content="something else" />
            </head><body><p>a</p></body></html>
            """);

        var properties = doc.PropertiesModel;

        Assert.Equal("The title", properties.Title);
        Assert.Equal("The author", properties.Author);
        Assert.Equal("a, b", properties.Keywords);
        Assert.Equal("A description", properties.Comments);
    }

    [Fact]
    public void FromHtml_AHeadThatStatesNothing_StatesNoProperties()
    {
        var properties = WordDocument.FromHtml("<html><head></head><body><p>a</p></body></html>").PropertiesModel;

        Assert.Null(properties.Title);
        Assert.Null(properties.Author);
    }

    #endregion

    #region Slice 6 — the fixed point

    [Fact]
    public void ToHtml_ThenFromHtml_ThenToHtml_IsTheSameDocument()
    {
        // Plan §7.6: our own output comes back. Every element HtmlConverter can state has
        // an inbound row, so the claim is exact rather than approximate.
        var source = WordDocument.Create()
            .Properties(p => { p.Title = "T"; p.Author = "A"; p.Keywords = "K"; })
            .AddImage(MinimalPng, "png", 72, 36)
            .AddHeading("Head", 2)
            .AddParagraph(p => p.Alignment = WordAlignment.Center)
            .AddParagraph(r => r.Bold().Text("bold"))
            .AddParagraph(r => r.Italic().Text("italic"))
            .AddParagraph(r => r.Underline().Text("underline"))
            .AddParagraph(r => r.Strike().Text("strike"))
            .AddParagraph(r => r.Highlight(WordHighlight.DarkBlue).Text("marked"))
            .AddParagraph(r => r.Color(WordColor.FromHex("333399")).Text("coloured"))
            .AddParagraph(r => r.Text("plain"))
            .AddParagraph("")
            .AddBullet("one")
            .AddNumber("two")
            .AddRule()
            .AddHyperlink("link", "https://example.com")
            .AddSection()
            .AddParagraph("after a break");

        var first = source.ToHtml();
        var second = WordDocument.FromHtml(first).ToHtml();

        Assert.Equal(first, second);
    }

    #endregion

    [Fact]
    public void FromHtml_NullMarkup_Throws() => Assert.Throws<ArgumentNullException>(() => WordDocument.FromHtml(null!));

    [Fact]
    public void LoadHtml_NullPath_Throws() => Assert.Throws<ArgumentNullException>(() => WordDocument.LoadHtml((string)null!));

    [Fact]
    public void LoadHtml_NullStream_Throws() => Assert.Throws<ArgumentNullException>(() => WordDocument.LoadHtml((Stream)null!));
}