using FluentDocx.Model;
using FluentDocx.Rendering;

namespace FluentDocx.Tests.Rendering;

/// <summary>
/// The resolution chain: run refines paragraph, paragraph refines style (or the heading
/// convention), style refines the engine default. Every value the run states wins;
/// everything else falls through the chain in order.
/// </summary>
public sealed class RunResolverTests
{
    private static readonly IReadOnlyDictionary<string, WordStyle> NoStyles =
        new Dictionary<string, WordStyle>();

    private static WordRun Run(string text) => new(text);

    [Fact]
    public void ARun_that_says_nothing_takes_the_paragraphs_answers()
    {
        var paragraph = new WordParagraph("text") { Bold = true, FontSize = 14 };
        var run = Run("text");

        var resolved = RunResolver.Resolve(run, paragraph, default);

        Assert.True(resolved.Font.Bold);
        Assert.Equal(14, resolved.Font.SizePt);
        // Nothing states a family, so the engine's Word-Normal default answers.
        Assert.Equal(RunResolver.DefaultFontFamilyName, resolved.Font.FamilyName);
    }

    [Fact]
    public void ARun_that_states_a_value_wins_over_the_paragraph()
    {
        var paragraph = new WordParagraph("text") { Bold = true, FontSize = 14 };
        var run = new WordRun("text") { Bold = false, FontSize = 10 };

        var resolved = RunResolver.Resolve(run, paragraph, default);

        Assert.False(resolved.Font.Bold);
        Assert.Equal(10, resolved.Font.SizePt);
    }

    [Fact]
    public void The_paragraph_wins_over_the_style()
    {
        var style = new WordStyle("cite") { Bold = true, FontSize = 9 };
        var styles = new Dictionary<string, WordStyle> { ["cite"] = style };
        var paragraph = new WordParagraph("text") { StyleName = "cite", FontSize = 11 };
        var run = Run("text");

        var baseFormatting = RunResolver.ResolveBase(paragraph, styles);
        var resolved = RunResolver.Resolve(run, paragraph, baseFormatting);

        // The style says bold and 9 pt; the paragraph restates the size, bold stands.
        Assert.True(resolved.Font.Bold);
        Assert.Equal(11, resolved.Font.SizePt);
    }

    [Fact]
    public void A_heading_resolves_bold_at_the_convention_size()
    {
        var paragraph = new WordParagraph("Title") { HeadingLevel = 1 };
        var run = Run("Title");

        var baseFormatting = RunResolver.ResolveBase(paragraph, NoStyles);
        var resolved = RunResolver.Resolve(run, paragraph, baseFormatting);

        Assert.True(resolved.Font.Bold);
        Assert.Equal(21, resolved.Font.SizePt); // max(12, 22 - 1)
    }

    [Fact]
    public void A_named_style_wins_over_the_heading_convention()
    {
        // The .docx writer emits one pStyle: a named style stands in for the heading
        // level's implication, so the resolver reads it the same way.
        var style = new WordStyle("Title") { FontSize = 26, Italic = true };
        var styles = new Dictionary<string, WordStyle> { ["Title"] = style };
        var paragraph = new WordParagraph("Title") { HeadingLevel = 1, StyleName = "Title" };
        var run = Run("Title");

        var baseFormatting = RunResolver.ResolveBase(paragraph, styles);
        var resolved = RunResolver.Resolve(run, paragraph, baseFormatting);

        Assert.Equal(26, resolved.Font.SizePt);
        Assert.True(resolved.Font.Italic);
        Assert.False(resolved.Font.Bold); // the style did not say bold; the heading would have
    }

    [Fact]
    public void Tracking_comes_from_the_first_place_that_states_it()
    {
        var paragraph = new WordParagraph("text") { CharacterSpacing = 1.5 };
        var run = Run("text");

        var fromParagraph = RunResolver.Resolve(run, paragraph, default);
        Assert.Equal(1.5, fromParagraph.Font.Tracking);

        var runWithOwn = new WordRun("text") { CharacterSpacing = 0.5 };
        var fromRun = RunResolver.Resolve(runWithOwn, paragraph, default);
        Assert.Equal(0.5, fromRun.Font.Tracking);
    }

    [Fact]
    public void Underline_without_a_style_reads_as_single()
    {
        var paragraph = new WordParagraph("text") { Underline = true };
        var run = Run("text");

        var resolved = RunResolver.Resolve(run, paragraph, default);

        Assert.True(resolved.Decorations.Underline);
        Assert.Equal(WordUnderline.Single, resolved.Decorations.UnderlineStyle);
    }

    [Fact]
    public void AnUnderline_without_any_statement_is_neither_drawn_nor_styled()
    {
        var run = Run("text");

        var resolved = RunResolver.Resolve(run, new WordParagraph("text"), default);

        Assert.False(resolved.Decorations.Underline);
        Assert.Equal(WordUnderline.None, resolved.Decorations.UnderlineStyle);
    }

    [Fact]
    public void Decorations_fall_through_run_paragraph_then_style()
    {
        var style = new WordStyle("red") { Color = WordColor.Red };
        var styles = new Dictionary<string, WordStyle> { ["red"] = style };
        var paragraph = new WordParagraph("text") { StyleName = "red", Strike = true };
        var run = new WordRun("text") { Highlight = WordHighlight.Yellow };

        var baseFormatting = RunResolver.ResolveBase(paragraph, styles);
        var resolved = RunResolver.Resolve(run, paragraph, baseFormatting);

        Assert.Equal(WordColor.Red, resolved.Decorations.Color);
        Assert.True(resolved.Decorations.Strike);
        Assert.Equal(WordHighlight.Yellow, resolved.Decorations.Highlight);
    }

    [Fact]
    public void The_engine_default_is_eleven_points_when_nothing_states_a_size()
    {
        var run = Run("text");

        var resolved = RunResolver.Resolve(run, new WordParagraph("text"), default);

        // Word's built-in Normal for a .docx that states no styles is 11 pt.
        Assert.Equal(RunResolver.DefaultFontSizePt, resolved.Font.SizePt);
        Assert.Equal(11, resolved.Font.SizePt);
    }

    [Fact]
    public void AnEmpty_family_is_not_a_statement()
    {
        var paragraph = new WordParagraph("text") { FontName = string.Empty };
        var run = new WordRun("text") { FontName = "Arial" };

        var resolved = RunResolver.Resolve(run, paragraph, default);

        Assert.Equal("Arial", resolved.Font.FamilyName);
    }

    [Fact]
    public void AFalse_statement_falls_through_to_the_style()
    {
        // The .docx writer emits w:b only when the answer is true — Word never sees a
        // "not bold", so it inherits the style's. A paragraph built through
        // AddParagraph carries a collapsed run whose false must not shadow the style.
        var style = new WordStyle("cite") { Bold = true, Italic = true };
        var styles = new Dictionary<string, WordStyle> { ["cite"] = style };
        var paragraph = new WordParagraph("text") { StyleName = "cite" };
        var run = new WordRun("text") { Bold = false, Italic = false };

        var baseFormatting = RunResolver.ResolveBase(paragraph, styles);
        var resolved = RunResolver.Resolve(run, paragraph, baseFormatting);

        Assert.True(resolved.Font.Bold);
        Assert.True(resolved.Font.Italic);
    }
}