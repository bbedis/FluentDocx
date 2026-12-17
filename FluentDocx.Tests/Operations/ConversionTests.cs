using System.Xml;
using FluentDocx.Model;

namespace FluentDocx.Tests.Operations;

/// <summary>
/// v7 Phase F — conversion without new dependencies: DOCX content to HTML and to
/// Markdown. The plan's acceptance: round-trip tests, and output valid for its target
/// format. The HTML validity check is literal — the converter's output is parsed as
/// XML, which proves every tag is balanced and every attribute quoted.
/// </summary>
public class ConversionTests
{
    /// <summary>A document that touches every element the converters dispatch on.</summary>
    private static WordDocument Rich()
    {
        var doc = WordDocument.Create();
        doc.Properties(p => { p.Title = "Rich & <titled>"; p.Author = "Author A"; p.Keywords = "k1, k2"; });
        doc.Header(h => h.Text("running head"));
        doc.Footer(f => f.Text("running foot"));
        doc.AddHeading("Title heading", 1);
        doc.AddParagraph(r =>
        {
            r.Bold().Text("bold ");
            r.Italic().Text("italic ");
            r.Text("plain");
        });
        doc.AddParagraph(p => { p.Text = "<script>alert(1)</script>"; });
        doc.AddTable(t =>
        {
            t.AddRow("a", "b|c");
            t.AddRow(row => row.AddCell(cell => { cell.Text = "spanned"; cell.ColSpan = 2; }));
        });
        doc.AddBullet("bullet");
        doc.AddNumber("first");
        doc.AddNumber("second");
        doc.AddRule();
        doc.AddHyperlink("the link", "https://example.com");
        doc.AddImage(Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="), "png");
        doc.AddFootnote("a note");
        doc.AddComment("a comment");
        return doc;
    }

    #region HTML

    [Fact]
    public void ToHtml_RichDocument_CarriesTheStructure()
    {
        var html = Rich().ToHtml();

        Assert.StartsWith("<!DOCTYPE html>", html);
        Assert.Contains("<title>Rich &amp; &lt;titled&gt;</title>", html);
        Assert.Contains("<meta name=\"author\"", html);
        Assert.Contains("<h1>Title heading</h1>", html);
        Assert.Contains("<strong>bold </strong>", html);
        Assert.Contains("<em>italic </em>", html);
        Assert.Contains("&lt;script&gt;alert(1)&lt;/script&gt;", html); // escaped, never live
        Assert.Contains("colspan=\"2\"", html);
        Assert.Contains("<td>b|c</td>", html); // a pipe in content is content, not markup
        Assert.Contains("<hr />", html);
        Assert.Contains("<a href=\"https://example.com\">the link</a>", html);
        Assert.Contains("data:image/png;base64,", html);
        Assert.Contains("<ul>", html);
        Assert.Contains("<ol>", html);
        Assert.Contains("<header", html);
        Assert.Contains("<footer", html);
        Assert.Contains("[comment] a comment", html);
    }

    [Fact]
    public void ToHtml_Output_IsWellFormed()
    {
        // "Valid for its target format", measured: the converter emits XHTML-shaped
        // HTML (self-closed voids, quoted attributes, balanced tags), so an XML parse
        // is the strictest cheap check that exists without a dependency.
        var html = Rich().ToHtml();
        var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Parse };
        using var reader = XmlReader.Create(new StringReader(html), settings);
        var doc = new XmlDocument { XmlResolver = null };
        doc.Load(reader);

        Assert.NotNull(doc.DocumentElement);
        Assert.Equal("html", doc.DocumentElement!.LocalName);
    }

    [Fact]
    public void ToHtml_HeadingLevelNine_ClampsToH6()
    {
        var doc = WordDocument.Create();
        doc.AddHeading("deep", 9);

        Assert.Contains("<h6>deep</h6>", doc.ToHtml());
    }

    [Fact]
    public void ToHtml_TwoNumberedLists_RestartTheirCounters()
    {
        // Markdown keeps counters; HTML lists don't need one — but the Markdown path
        // must reset between blocks, and this pins the HTML side stays well-formed.
        var doc = WordDocument.Create();
        doc.AddNumber("one");
        doc.AddParagraph("between");
        doc.AddNumber("two");

        var html = doc.ToHtml();
        Assert.Contains("<ol>", html);
        Assert.Equal(2, CountOccurrences(html, "</ol>"));
    }

    [Fact]
    public void ToHtml_EmptyDocument_IsStillAValidDocument()
    {
        var html = WordDocument.Create().ToHtml();

        Assert.StartsWith("<!DOCTYPE html>", html);
        Assert.Contains("<body>", html);
        Assert.Contains("</html>", html);
    }

    [Fact]
    public void ToHtml_JavascriptHref_RendersAsPlainText()
    {
        var doc = WordDocument.Create();
        doc.AddHyperlink("click me", "javascript:alert(1)");
        doc.AddHyperlink("mail", "mailto:someone@example.com");
        doc.AddHyperlink("relative", "docs/file.html");

        var html = doc.ToHtml();

        // A scheme that runs script never becomes an anchor — the text stays, the link goes.
        Assert.DoesNotContain("javascript:", html);
        Assert.Contains("click me", html);
        Assert.Contains("<a href=\"mailto:someone@example.com\">mail</a>", html);
        Assert.Contains("<a href=\"docs/file.html\">relative</a>", html);
        Assert.DoesNotContain("<a href=\"javascript", html);
    }

    #endregion

    #region Markdown

    [Fact]
    public void ToMarkdown_RichDocument_CarriesTheStructure()
    {
        var md = Rich().ToMarkdown();

        Assert.Contains("# Title heading", md);
        Assert.Contains("**bold**", md);
        Assert.Contains("*italic*", md);
        Assert.Contains("| a | b\\|c |", md);   // the pipe is escaped in the cell
        Assert.Contains("| --- | --- |", md);   // header separator row
        Assert.Contains("- bullet", md);
        Assert.Contains("1. first", md);
        Assert.Contains("2. second", md);
        Assert.Contains("---", md);
        Assert.Contains("[the link](https://example.com)", md);
        Assert.Contains("![png](data:image/png;base64,", md);
        Assert.Contains("[comment] a comment", md);
        Assert.Contains("1. a note", md);        // footnote renders inline, PDF-style
    }

    [Fact]
    public void ToMarkdown_TwoNumberedLists_RestartTheirCounters()
    {
        var doc = WordDocument.Create();
        doc.AddNumber("one");
        doc.AddNumber("two");
        doc.AddParagraph("between");
        doc.AddNumber("three");

        var md = doc.ToMarkdown();
        Assert.Contains("1. one", md);
        Assert.Contains("2. two", md);
        Assert.Contains("1. three", md); // the counter restarted, not "3."
        Assert.DoesNotContain("3.", md);
    }

    [Fact]
    public void ToMarkdown_EmptyDocument_IsEmpty()
    {
        Assert.Equal(string.Empty, WordDocument.Create().ToMarkdown());
    }

    [Fact]
    public void ToMarkdown_SpecialCharacters_AreEscaped()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("2 * 3 < 4 & 5 > 2 [x] {y} #tag");
        doc.AddBullet("a|b");
        doc.AddParagraph(r => r.Bold().Text("a*b"));
        doc.AddHyperlink("[click](up)", "https://example.com");
        doc.AddTable(t => t.AddRow("c*d"));

        var md = doc.ToMarkdown();

        // Content that looks like markup renders as content.
        Assert.Contains(@"2 \* 3 \< 4 & 5 \> 2 \[x\] \{y\} \#tag", md);
        Assert.Contains(@"- a\|b", md);
        Assert.Contains(@"**a\*b**", md);
        // The inner brackets are escaped content; the outer pair is the link's own syntax.
        Assert.Contains(@"[\[click\](up)](https://example.com)", md);
        Assert.Contains(@"| c\*d |", md);
    }

    #endregion

    #region Round-trip

    [Fact]
    public void Conversion_SurvivesADocxRoundTrip()
    {
        // The plan's round-trip requirement: build → save → load → convert must carry
        // the same content as build → convert.
        var path = Path.Combine(Path.GetTempPath(), $"fdx-conv-{Guid.NewGuid():N}.docx");
        try
        {
            var built = Rich();
            built.SaveAs(path);

            using var loadedStream = File.OpenRead(path);
            var loaded = WordDocument.Load(loadedStream);

            var fromBuiltHtml = built.ToHtml();
            var fromLoadedHtml = loaded.ToHtml();
            var fromBuiltMd = built.ToMarkdown();
            var fromLoadedMd = loaded.ToMarkdown();

            // The built document converts with per-run granularity…
            Assert.Contains("<strong>bold </strong>", fromBuiltHtml);
            Assert.Contains("**bold**", fromBuiltMd);

            // …while the loaded document converts at paragraph granularity: the loader
            // flattens run properties into the paragraph (OpenXmlDocxLoader), so bold
            // survives as a paragraph property, not per run. The content survives;
            // the run split does not — that is the loader's stated shape, not a loss
            // introduced by conversion.
            Assert.Contains("<h1>Title heading</h1>", fromLoadedHtml);
            Assert.Contains("<strong>", fromLoadedHtml);
            Assert.Contains("# Title heading", fromLoadedMd);
            Assert.Contains("**", fromLoadedMd);
            // The loader's URI normaliser gives a bare host a trailing slash — the
            // established round-trip behaviour (see DeterminismTests), so assert the
            // prefix, not the exact URL.
            Assert.Contains("[the link](https://example.com", fromLoadedMd);
        }
        finally
        {
            File.Delete(path);
        }
    }

    #endregion

    #region Converter paths the rich document does not reach

    [Fact]
    public void ToHtml_KitchenSink_CoversEveryElementKind()
    {
        var doc = WordDocument.Create();
        doc.SetWatermark("draft"); // no HTML page model — dropped, and must not crash
        doc.Header(h => h.AlignCenter().Text("head"));
        doc.Footer(f => f.AlignRight().Text("foot"));
        doc.AddParagraph(p => { p.Text = "justified"; p.Alignment = WordAlignment.Justify; });
        doc.AddParagraph(p => { p.Text = "para-bold"; p.Bold = true; }); // no runs: paragraph-level path
        doc.AddParagraph(r =>
        {
            r.Underline().Text("under ");
            r.Strike().Text("strike ");
            r.Highlight(WordHighlight.Yellow).Text("high ");
            r.Color(WordColor.Red).Text("red");
        });
        doc.AddParagraph(r => r.Bold().Text("   ")); // whitespace-only run: nothing to emphasise
        doc.AddSection();
        doc.AddImage(Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="),
            "gif", widthPt: 72, heightPt: 36);
        doc.AddElements(
        [
            new WordField(WordFieldKind.Page),
            new WordField(WordFieldKind.Hyperlink) { DisplayResult = "https://field.example" },
            new WordField(WordFieldKind.Seq),
            new WordBookmark("anchor", "bookmarked."),
            new WordContentControl("tag1", "Alias One", "control text"),
            new WordRevision(WordRevisionKind.Insertion, "added text") { Author = "Auth" },
        ]);
        doc.AddTable(t => t.AddRow("x"));
        doc.AddBullet("b");
        doc.AddNumber("n"); // ul → ol switch closes the ul first

        var html = doc.ToHtml();

        Assert.Contains("[PAGE]", html);                    // field placeholder
        Assert.Contains("https://field.example", html);      // hyperlink field's cached result
        Assert.Contains("[Seq]", html);                      // unlisted kind → [KIND]
        Assert.Contains("bookmarked.", html);
        Assert.Contains("[tag1 — Alias One] control text", html);
        Assert.Contains("[insertion — Auth] added text", html);
        Assert.Contains("<mark data-highlight=\"Yellow\">", html);
        Assert.Contains("<u>under </u>", html);
        Assert.Contains("<del>strike </del>", html);
        Assert.Contains("color:#", html);
        Assert.Contains("text-align:justify", html);
        Assert.Contains("<header style=\"text-align:center\">", html);
        Assert.Contains("<footer style=\"text-align:right\">", html);
        Assert.Contains("<strong>para-bold</strong>", html);  // paragraph-level, no runs
        Assert.Contains("page-break-before", html);            // section break
        Assert.Contains("data:image/gif;base64,", html);
        Assert.Contains("width=\"96\" height=\"48\"", html);   // 72pt/36pt at 96dpi
        Assert.Equal(1, CountOccurrences(html, "<ul>"));
        Assert.Equal(1, CountOccurrences(html, "<ol>"));
    }

    [Fact]
    public void ToMarkdown_KitchenSink_CoversEveryElementKind()
    {
        var doc = WordDocument.Create();
        doc.Header(h => h.AlignLeft().Text("head"));
        doc.AddParagraph(p => { p.Text = "left-aligned"; p.Alignment = WordAlignment.Left; });
        doc.AddParagraph(p => { p.Text = "centered"; p.Alignment = WordAlignment.Center; });
        doc.AddParagraph(p => { p.Text = "right-aligned"; p.Alignment = WordAlignment.Right; });
        doc.AddParagraph(p => { p.Text = "justified"; p.Alignment = WordAlignment.Justify; });
        doc.AddParagraph(r => r.Strike().Text("gone"));
        doc.AddParagraph(r => r.Bold().Text("   ")); // whitespace-only: returned as-is
        doc.AddElements(
        [
            new WordField(WordFieldKind.NumPages),
            new WordField(WordFieldKind.Date),
            new WordField(WordFieldKind.Time),
            new WordField(WordFieldKind.Author),
            new WordField(WordFieldKind.Template),
            new WordField(WordFieldKind.Hyperlink), // no display result → placeholder
            new WordContentControl("tag-only"),
            new WordRevision(WordRevisionKind.Deletion, "removed"),
            new WordTableOfContents(),
        ]);
        doc.AddTable(t => { }); // empty table: no separator row
        doc.AddEndnote("an end");

        var md = doc.ToMarkdown();

        Assert.Contains("~~gone~~", md);
        Assert.Contains("[NUMPAGES]", md);
        Assert.Contains("[AUTHOR]", md);
        Assert.Contains("[TEMPLATE]", md);
        Assert.Contains("[HYPERLINK]", md);
        Assert.DoesNotContain("[Seq]", md); // no Seq field in this document
        Assert.Contains("[tag-only]", md);
        Assert.Contains("[deletion] removed", md);
        Assert.Contains("Table of contents.", md);
        Assert.Contains("1. an end", md);
        // The empty table contributes no pipe rows.
        Assert.DoesNotContain("| --- |", md);
    }

    [Fact]
    public void RawParagraph_NoRuns_ParagraphLevelFormatApplies()
    {
        // The fluent AddParagraph collapses flat formatting into a run; a paragraph
        // built raw and added through AddElements keeps its properties at paragraph
        // level with no runs — the converter must still render the emphasis.
        var doc = WordDocument.Create();
        doc.AddElements(
        [
            new WordParagraph("flat") { Bold = true, Italic = true, Underline = true, Strike = true, Highlight = WordHighlight.Cyan, Color = WordColor.Blue, Alignment = WordAlignment.Left },
        ]);

        var html = doc.ToHtml();
        // Each property wraps the one before it: bold innermost, colour outermost.
        Assert.Matches("<span style=\"color:#\\w+\"><mark data-highlight=\"Cyan\"><del><u><em><strong>flat</strong></em></u></del></mark></span>", html);

        var md = doc.ToMarkdown();
        Assert.Contains("***~~flat~~***", md);
    }

    [Fact]
    public void ToHtml_DateAndTimeFields_ResolveNow()
    {
        var doc = WordDocument.Create();
        doc.AddElements([new WordField(WordFieldKind.Date), new WordField(WordFieldKind.Time)]);

        var html = doc.ToHtml();
        Assert.Contains(DateTime.UtcNow.ToString("yyyy-MM-dd"), html);
    }

    [Fact]
    public void ToMarkdown_MissingTocPlaceholder_UsesTheDefault()
    {
        var doc = WordDocument.Create();
        doc.AddElements([new WordTableOfContents()]);

        Assert.Contains("Table of contents.", doc.ToMarkdown());
        Assert.Contains("Table of contents.", doc.ToHtml());
    }

    #endregion

    private static int CountOccurrences(string haystack, string needle)
    {
        var count = 0;
        var index = 0;
        while ((index = haystack.IndexOf(needle, index, StringComparison.Ordinal)) >= 0)
        {
            count++;
            index += needle.Length;
        }
        return count;
    }
}