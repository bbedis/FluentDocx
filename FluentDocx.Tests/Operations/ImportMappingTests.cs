using FluentDocx.Operations;

namespace FluentDocx.Tests.Operations;

/// <summary>
/// The shared half of FR-25's import: the URL allowlist both conversion directions use,
/// the one style declaration the import reads, and the extension list <c>Load</c> routes
/// on. Each is a trust boundary — a scheme that runs script is not a link, and a path
/// that is not markup does not route.
/// </summary>
public class ImportMappingTests
{
    [Theory]
    [InlineData("https://example.com/a", true)]
    [InlineData("http://example.com", true)]
    [InlineData("mailto:a@b.c", true)]
    [InlineData("/absolute/path", true)]
    [InlineData("relative/path.html", true)]
    [InlineData("anchor#top", true)]
    [InlineData("query?a=b", true)]
    [InlineData("", true)]
    [InlineData(null, true)]
    [InlineData("javascript:alert(1)", false)]
    [InlineData("JAVASCRIPT:alert(1)", false)]
    [InlineData("vbscript:msgbox", false)]
    [InlineData("data:text/html,<script>", false)]
    [InlineData("file:///etc/passwd", false)]
    public void IsSafeScheme_AllowsWhatCannotRunScript(string? url, bool expected)
        => Assert.Equal(expected, ImportMapping.IsSafeScheme(url));

    [Fact]
    public void IsSafeScheme_TheFirstColonDecides_WhereTheSchemeEnds()
    {
        // A separator before the first colon means that colon belongs to the path.
        Assert.True(ImportMapping.IsSafeScheme("notes/2026:q4.html"));
        // A drive letter reads as a one-character scheme instead, and is not on the list —
        // an href is a web URL, never a file path, so this is the answer we want anyway.
        Assert.False(ImportMapping.IsSafeScheme("C:/docs/a:b.html"));
    }

    [Theory]
    [InlineData("page-break-before:always", true)]
    [InlineData("PAGE-BREAK-BEFORE: ALWAYS", true)]
    [InlineData("  page-break-before : always  ", true)]
    [InlineData("text-align:center;page-break-before:always", true)]
    [InlineData("color:red; PAGE-BREAK-BEFORE:ALWAYS ;font-weight:bold", true)]
    [InlineData("page-break-before:auto", false)]
    [InlineData("page-break-inside:avoid", false)]
    [InlineData("page-break-before", false)]
    [InlineData("text-align:center", false)]
    [InlineData("", false)]
    [InlineData(null, false)]
    public void StatesPageBreakBefore_ReadsTheDeclarationTheImportReads(string? style, bool expected)
        => Assert.Equal(expected, ImportMapping.StatesPageBreakBefore(style));

    [Theory]
    [InlineData("color:#333399", "color", "#333399")]
    [InlineData("COLOR : #ABC ; Font-Weight:bold", "font-weight", "bold")]
    [InlineData("text-decoration:underline line-through", "text-decoration", "underline line-through")]
    [InlineData("color:red", "background-color", null)]
    [InlineData("color", "color", null)]
    [InlineData("", "color", null)]
    [InlineData(null, "color", null)]
    public void CssValue_ReadsOneDeclaration_TrimmedAndLowercased(string? style, string property, string? expected)
        => Assert.Equal(expected, ImportMapping.CssValue(style, property));

    [Theory]
    [InlineData("#333399", true, "333399")]
    [InlineData("333399", true, "333399")]
    [InlineData("#abc", true, "AABBCC")]
    [InlineData(" red", false, null)]
    [InlineData("rgb(1,2,3)", false, null)]
    [InlineData("#12345", false, null)]
    [InlineData("#zzzzzz", false, null)]
    [InlineData("", false, null)]
    [InlineData(null, false, null)]
    public void TryColor_ReadsHexAndNothingItWouldHaveToGuess(string? text, bool readable, string? hex)
    {
        var ok = ImportMapping.TryColor(text, out var color);

        Assert.Equal(readable, ok);
        if (readable)
        {
            Assert.Equal(hex, color!.Hex);
        }
        else
        {
            Assert.Null(color);
        }
    }

    [Theory]
    [InlineData("center", true, FluentDocx.Model.WordAlignment.Center)]
    [InlineData("CENTER", true, FluentDocx.Model.WordAlignment.Center)]
    [InlineData("justify", true, FluentDocx.Model.WordAlignment.Justify)]
    [InlineData("middle", false, null)]
    [InlineData(null, false, null)]
    public void TryAlignment_ReadsWhatTheCssNames(string? value, bool readable, FluentDocx.Model.WordAlignment? expected)
    {
        var ok = ImportMapping.TryAlignment(value, out var alignment);

        Assert.Equal(readable, ok);
        Assert.Equal(expected, alignment);
    }

    [Theory]
    [InlineData("DarkBlue", true, FluentDocx.Model.WordHighlight.DarkBlue)]
    [InlineData("yellow", true, FluentDocx.Model.WordHighlight.Yellow)]
    [InlineData("#FFFF00", false, null)]
    [InlineData("", false, null)]
    [InlineData(null, false, null)]
    public void TryHighlight_ReadsTheNameFromOoxmlsOwnSet(string? name, bool readable, FluentDocx.Model.WordHighlight? expected)
    {
        var ok = ImportMapping.TryHighlight(name, out var highlight);

        Assert.Equal(readable, ok);
        Assert.Equal(expected, highlight);
    }

    [Theory]
    [InlineData("logo.png", true)]
    [InlineData("images/logo.png", true)]
    [InlineData("images/2026:q4.png", true)]
    [InlineData("./logo.png", true)]
    [InlineData("/absolute/logo.png", false)]
    [InlineData("\\absolute\\logo.png", false)]
    [InlineData("C:/docs/logo.png", false)]
    [InlineData("file:///etc/passwd", false)]
    [InlineData("https://example.com/a.png", false)]
    [InlineData("//host/share/a.png", false)]
    [InlineData("", false)]
    [InlineData(null, false)]
    public void IsBesideTheInput_NamesAFileAndNothingElse(string? url, bool expected)
        => Assert.Equal(expected, ImportMapping.IsBesideTheInput(url));

    [Theory]
    [InlineData("report.html", true)]
    [InlineData("report.htm", true)]
    [InlineData("REPORT.HTML", true)]
    [InlineData("/tmp/a/b.HTM", true)]
    [InlineData("report.docx", false)]
    [InlineData("notes.md", false)]
    [InlineData("noextension", false)]
    [InlineData("archive.tar.gz", false)]
    public void IsMarkupPath_RoutesOnTheExtension(string path, bool expected)
        => Assert.Equal(expected, ImportMapping.IsMarkupPath(path));
}