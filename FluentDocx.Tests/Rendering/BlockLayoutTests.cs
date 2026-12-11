using FluentDocx.Model;
using FluentDocx.Rendering;

namespace FluentDocx.Tests.Rendering;

/// <summary>
/// Element → block: every element reduces to the block the composer flows, with the
/// geometry and the resolved formatting the renderer will need. Measured against the
/// deterministic measurer so the expected positions are exact.
/// </summary>
public sealed class BlockLayoutTests
{
    /// <summary>A page wide enough that wrapping is never the point of these tests.</summary>
    private static readonly PageGeometry Wide =
        new(PageGeometry.A4WidthPt, PageGeometry.A4HeightPt, 72, 72, 72, 72);

    /// <summary>A 100 pt content box with no margins — indents and alignment read exact.</summary>
    private static readonly PageGeometry Box = new(100, 200, 0, 0, 0, 0);

    private const string OnePixelPng =
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

    private static BlockLayout LayoutFor(WordDocument doc, PageGeometry? geometry = null) =>
        new(new FixedWidthMeasurer(0.5), geometry ?? Wide, doc.Model.Styles);

    private static string TextOf(LayoutBlock block) =>
        string.Concat(((ParagraphBlock)block).Lines.SelectMany(line => line.Fragments).Select(f => f.Text));

    // --- Paragraphs ---

    [Fact]
    public void A_paragraph_becomes_a_block_carrying_its_lines_and_spacing()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p =>
        {
            p.Text = "hello";
            p.SpacingBefore = 5;
            p.SpacingAfter = 7;
            p.KeepWithNext = true;
            p.KeepLines = true;
            p.PageBreakBefore = true;
        });

        var block = Assert.IsType<ParagraphBlock>(Assert.Single(LayoutFor(doc).Layout(doc.Model.Elements)));

        Assert.Equal(5, block.SpacingBeforePt);
        Assert.Equal(7, block.SpacingAfterPt);
        Assert.True(block.KeepWithNext);
        Assert.True(block.KeepLines);
        Assert.True(block.PageBreakBefore);
        // "hello" is five characters at the 11 pt Word-Normal default under the fixed
        // measurer: one 11 pt line.
        Assert.Equal(11, block.HeightPt, precision: 6);
        Assert.Single(block.Lines);
    }

    [Fact]
    public void An_empty_paragraphs_blank_line_stands_at_the_mark_face_not_the_paragraphs()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p =>
        {
            p.FontSize = 11;
            p.MarkFontName = "Trebuchet MS";
            p.MarkFontSizePt = 14;
        });

        var block = Assert.IsType<ParagraphBlock>(
            Assert.Single(LayoutFor(doc).Layout(doc.Model.Elements)));

        // The mark states a 14 pt face: the blank line stands at 14, not at the
        // paragraph's own 11 — the way Word stands a blank line at its mark.
        Assert.Equal(14, block.HeightPt, precision: 6);
    }

    [Fact]
    public void A_paragraphs_stated_border_reaches_its_block()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p =>
        {
            p.Text = "ruled";
            p.Borders(WordBorderSide.Bottom, WordBorder.Single, WordColor.Red);
        });

        var block = Assert.IsType<ParagraphBlock>(Assert.Single(LayoutFor(doc).Layout(doc.Model.Elements)));

        Assert.True(block.Borders.TryGetValue(WordBorderSide.Bottom, out var border));
        Assert.Equal(WordBorder.Single, border.Style);
        Assert.Equal(WordColor.Red, border.Color);
    }

    [Fact]
    public void A_heading_resolves_bold_at_the_convention_size()
    {
        var doc = WordDocument.Create();
        doc.AddHeading("Title", 1);

        var block = Assert.IsType<ParagraphBlock>(Assert.Single(LayoutFor(doc).Layout(doc.Model.Elements)));
        var fragment = block.Lines[0].Fragments[0];

        Assert.True(fragment.Font.Bold);
        Assert.Equal(21, fragment.Font.SizePt); // max(12, 22 - 1)
    }

    [Fact]
    public void A_named_style_refines_the_runs_under_it()
    {
        var doc = WordDocument.Create();
        doc.Style("cite", s => { s.FontSize = 9; s.Italic = true; });
        doc.AddParagraph(p => { p.Text = "quoted"; p.StyleName = "cite"; });

        var block = Assert.IsType<ParagraphBlock>(Assert.Single(LayoutFor(doc).Layout(doc.Model.Elements)));
        var fragment = block.Lines[0].Fragments[0];

        Assert.Equal(9, fragment.Font.SizePt);
        Assert.True(fragment.Font.Italic);
    }

    [Fact]
    public void AnEmpty_document_lays_out_no_blocks()
    {
        var doc = WordDocument.Create();

        Assert.Empty(LayoutFor(doc).Layout(doc.Model.Elements));
    }

    // --- Rules, sections, tables ---

    [Fact]
    public void A_rule_becomes_a_rule_block_at_its_own_weight()
    {
        var doc = WordDocument.Create();
        doc.AddRule(2, WordColor.Red);

        var block = Assert.IsType<RuleBlock>(Assert.Single(LayoutFor(doc).Layout(doc.Model.Elements)));

        Assert.Equal(2, block.WeightPt);
        Assert.Equal(2, block.HeightPt);
        Assert.Equal(WordColor.Red, block.Color);
    }

    [Fact]
    public void A_section_becomes_a_hard_page_break()
    {
        var doc = WordDocument.Create();
        doc.AddSection();

        Assert.IsType<PageBreakBlock>(Assert.Single(LayoutFor(doc).Layout(doc.Model.Elements)));
    }

    [Fact]
    public void A_table_becomes_a_table_block()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow("a", "b"));

        var block = Assert.IsType<TableBlock>(Assert.Single(LayoutFor(doc).Layout(doc.Model.Elements)));

        // The block carries the laid-out table, not the element: the grid and the rows
        // are already decided by the time the composer sees it.
        Assert.NotNull(block.Table);
        Assert.Single(block.Table.Rows);
        Assert.Equal(2, block.Table.Rows[0].Cells.Count);
    }

    // --- Images ---

    [Fact]
    public void An_image_with_a_stated_size_uses_it()
    {
        var doc = WordDocument.Create();
        doc.AddImage(Convert.FromBase64String(OnePixelPng), "png", 10, 20);

        var block = Assert.IsType<ImageBlock>(Assert.Single(LayoutFor(doc).Layout(doc.Model.Elements)));

        Assert.Equal(10, block.WidthPt);
        Assert.Equal(20, block.HeightPt);
    }

    [Fact]
    public void An_image_without_a_size_uses_its_intrinsic_one()
    {
        // The one-pixel PNG at 96 DPI stands 0.75 pt tall — the resolution Word
        // assumes for an image that carries no extent.
        var doc = WordDocument.Create();
        doc.AddImage(Convert.FromBase64String(OnePixelPng), "png");

        var block = Assert.IsType<ImageBlock>(Assert.Single(LayoutFor(doc).Layout(doc.Model.Elements)));

        Assert.Equal(0.75, block.WidthPt, precision: 6);
        Assert.Equal(0.75, block.HeightPt, precision: 6);
    }

    [Fact]
    public void An_undecodable_image_lays_out_at_zero_rather_than_losing_the_document()
    {
        var doc = WordDocument.Create();
        doc.AddImage([1, 2, 3], "png");

        var block = Assert.IsType<ImageBlock>(Assert.Single(LayoutFor(doc).Layout(doc.Model.Elements)));

        Assert.Equal(0, block.HeightPt);
    }

    [Fact]
    public void An_empty_paragraph_keeps_a_line_of_the_marks_face()
    {
        // The blank lines between the sections of a loaded document are paragraphs
        // the model carries empty; they must not collapse to zero height.
        var doc = WordDocument.Create();
        doc.AddParagraph(p => p.Text = string.Empty);

        var block = Assert.IsType<ParagraphBlock>(Assert.Single(LayoutFor(doc).Layout(doc.Model.Elements)));

        Assert.Single(block.Lines);
        Assert.Equal(11, block.HeightPt, precision: 6); // the 11 pt Word-Normal default
    }

    // --- Lists ---

    [Fact]
    public void ABullet_is_prefixed_with_the_bullet_glyph()
    {
        var doc = WordDocument.Create();
        doc.AddBullet("first");

        var block = Assert.IsType<ParagraphBlock>(
            Assert.Single(LayoutFor(doc).Layout(doc.Model.Elements)));
        var fragments = block.Lines[0].Fragments;

        // The marker sits at the left and the tab lands the text at the hanging indent —
        // the way Word wraps a list rather than running the text under the marker.
        Assert.Equal("•", fragments[0].Text);
        Assert.Equal(0, fragments[0].X, precision: 6);
        Assert.Equal("first", fragments[1].Text);
        Assert.Equal(18, fragments[1].X, precision: 6);
    }

    [Fact]
    public void ABullet_draws_the_private_use_markers_translated_out_of_their_faces()
    {
        // The Symbol bullet (F0B7) and the Wingdings square (F0A7) are characters only
        // those fonts draw; the engine substitutes the faces anyway, so the marker the
        // item states is translated into the character any face draws — and drawn in
        // the item's own face, not the marker font's.
        var doc = WordDocument.Create();
        doc.AddElement(new WordListItem("symbol", false)
        {
            MarkerGlyph = "",
            MarkerFontName = "Symbol",
        });
        doc.AddElement(new WordListItem("square", false)
        {
            MarkerGlyph = "",
            MarkerFontName = "Wingdings",
        });

        var blocks = LayoutFor(doc).Layout(doc.Model.Elements);

        Assert.Equal("•", Assert.IsType<ParagraphBlock>(blocks[0]).Lines[0].Fragments[0].Text);
        Assert.Equal("▪", Assert.IsType<ParagraphBlock>(blocks[1]).Lines[0].Fragments[0].Text);
    }

    [Fact]
    public void ABullet_draws_a_plain_marker_in_the_family_the_level_states()
    {
        // The Courier New circle at level one is a character any face draws — it keeps
        // the family the numbering level states, at the item's size.
        var doc = WordDocument.Create();
        doc.AddElement(new WordListItem("ring", false)
        {
            MarkerGlyph = "o",
            MarkerFontName = "Courier New",
        });

        var fragment = Assert.IsType<ParagraphBlock>(
            Assert.Single(LayoutFor(doc).Layout(doc.Model.Elements)))
            .Lines[0].Fragments[0];

        Assert.Equal("o", fragment.Text);
        Assert.Equal("Courier New", fragment.Font.FamilyName);
    }

    [Fact]
    public void ANumbered_list_counts_its_items_and_restarts_after_a_break()
    {
        var doc = WordDocument.Create();
        doc.AddNumber("one");
        doc.AddNumber("two");
        doc.AddParagraph("a break");
        doc.AddNumber("restart");

        var texts = LayoutFor(doc).Layout(doc.Model.Elements).Select(TextOf).ToArray();

        // The marker and the text are separate fragments (the tab between them is the
        // advance, not text), so the counts read "1.one", "2.two" — and restart at 1.
        Assert.Equal(["1.one", "2.two", "a break", "1.restart"], texts);
    }

    // --- Hyperlinks, fields, notes and the inline rest ---

    [Fact]
    public void A_hyperlink_is_drawn_in_the_word_link_colour_underlined()
    {
        var doc = WordDocument.Create();
        doc.AddHyperlink("a link", "https://example.com");

        var block = Assert.IsType<ParagraphBlock>(Assert.Single(LayoutFor(doc).Layout(doc.Model.Elements)));
        var decorations = block.Lines[0].Fragments[0].Decorations;

        Assert.Equal("a link", block.Lines[0].Fragments[0].Text);
        // WordColor compares by reference — the hex is the value equality.
        Assert.Equal("0563C1", decorations.Color?.Hex);
        Assert.True(decorations.Underline);
        Assert.Equal(WordUnderline.Single, decorations.UnderlineStyle);
    }

    [Fact]
    public void A_body_field_reduces_to_the_placeholder_the_questpdf_path_shipped()
    {
        var doc = WordDocument.Create();
        doc.AddElements([WordField.Page(), WordField.NumPages(), WordField.Author()]);

        var texts = LayoutFor(doc).Layout(doc.Model.Elements).Select(TextOf).ToArray();

        Assert.Equal(["[PAGE]", "[NUMPAGES]", "[AUTHOR]"], texts);
    }

    [Fact]
    public void AFootnote_carries_its_stated_number_or_a_counted_one()
    {
        var doc = WordDocument.Create();
        doc.AddFootnote("first");
        doc.AddElements([new WordFootnote("seventh") { ReferenceNumber = 7 }]);
        doc.AddFootnote("second");

        var texts = LayoutFor(doc).Layout(doc.Model.Elements).Select(TextOf).ToArray();

        Assert.Equal(["1. first", "7. seventh", "2. second"], texts);
    }

    [Fact]
    public void AnEndnote_counts_on_its_own_scale()
    {
        var doc = WordDocument.Create();
        doc.AddEndnote("only");

        Assert.Equal("1. only", TextOf(Assert.Single(LayoutFor(doc).Layout(doc.Model.Elements))));
    }

    [Fact]
    public void A_comment_keeps_its_attribution_inline()
    {
        var doc = WordDocument.Create();
        doc.AddElements(
        [
            new WordComment("text") { Author = "Ann" },
            new WordComment("anonymous"),
        ]);

        var texts = LayoutFor(doc).Layout(doc.Model.Elements).Select(TextOf).ToArray();

        Assert.Equal(["[comment — Ann] text", "[comment] anonymous"], texts);
    }

    [Fact]
    public void A_content_control_keeps_its_label_inline()
    {
        var doc = WordDocument.Create();
        doc.AddElements(
        [
            new WordContentControl("name", "Full name", "value"),
            new WordContentControl("tag"),
        ]);

        var texts = LayoutFor(doc).Layout(doc.Model.Elements).Select(TextOf).ToArray();

        // The trailing space after "[tag]" is the wrap point's space — layout drops
        // it, as it drops every space a break falls on.
        Assert.Equal(["[name — Full name] value", "[tag]"], texts);
    }

    [Fact]
    public void A_table_of_contents_renders_its_placeholder()
    {
        var doc = WordDocument.Create();
        doc.AddElements([new WordTableOfContents { Placeholder = "See below." }]);

        Assert.Equal("See below.", TextOf(Assert.Single(LayoutFor(doc).Layout(doc.Model.Elements))));
    }

    [Fact]
    public void A_bookmark_renders_its_text()
    {
        var doc = WordDocument.Create();
        doc.AddElements([new WordBookmark("anchor", "anchored")]);

        Assert.Equal("anchored", TextOf(Assert.Single(LayoutFor(doc).Layout(doc.Model.Elements))));
    }

    [Fact]
    public void A_revision_marks_its_kind_inline()
    {
        var doc = WordDocument.Create();
        doc.AddElements(
        [
            new WordRevision(WordRevisionKind.Insertion, "added") { Author = "Ann" },
            new WordRevision(WordRevisionKind.Deletion, "removed"),
        ]);

        var texts = LayoutFor(doc).Layout(doc.Model.Elements).Select(TextOf).ToArray();

        Assert.Equal(["[insertion — Ann] added", "[deletion] removed"], texts);
    }

    // --- Indents and alignment reach the lines ---

    [Fact]
    public void A_first_line_indent_moves_only_the_first_line()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p =>
        {
            p.Text = "aa bb cc dd ee ff";
            p.FirstLineIndent = 25;
        });

        var block = Assert.IsType<ParagraphBlock>(Assert.Single(LayoutFor(doc, Box).Layout(doc.Model.Elements)));

        // Six characters at 6 pt: the first line holds what fits 75 pt of it and
        // starts 25 pt in; the rest starts back at the margin.
        Assert.Equal(25, block.Lines[0].Fragments[0].X);
        Assert.Equal(0, block.Lines[1].Fragments[0].X);
    }

    [Fact]
    public void AHanging_indent_hangs_the_first_line_back_past_the_left_indent()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p =>
        {
            p.Text = "aa bb cc dd ee ff";
            p.LeftIndent = 36;
            p.HangingIndent = 18;
        });

        var block = Assert.IsType<ParagraphBlock>(Assert.Single(LayoutFor(doc, Box).Layout(doc.Model.Elements)));

        // The first line starts 36 - 18 = 18 pt in and is that much wider; the rest
        // starts at the 36 pt indent.
        Assert.Equal(18, block.Lines[0].Fragments[0].X);
        Assert.Equal(36, block.Lines[1].Fragments[0].X);
    }

    [Fact]
    public void ACentred_paragraph_insets_its_line_by_half_the_leftover()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph(p => { p.Text = "hello"; p.Alignment = WordAlignment.Center; });

        var block = Assert.IsType<ParagraphBlock>(Assert.Single(LayoutFor(doc, Box).Layout(doc.Model.Elements)));

        // "hello" is 27.5 pt in a 100 pt box (5 characters at the 11 pt default's 5.5 pt
        // advance): 72.5 pt of slack, half of it on each side.
        Assert.Equal(36.25, block.Lines[0].Fragments[0].X, precision: 6);
    }
}