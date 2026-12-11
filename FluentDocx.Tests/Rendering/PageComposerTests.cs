using FluentDocx.Model;
using FluentDocx.Rendering;

namespace FluentDocx.Tests.Rendering;

/// <summary>
/// The pagination rules, against blocks built by hand so the expected page counts and
/// positions are exact: a line that would cross the bottom ends the page, a hard break
/// is a hard break, a kept group moves together when it fits and is laid out anyway
/// when it cannot, and space-before is dropped at the top of a page.
/// </summary>
public sealed class PageComposerTests
{
    /// <summary>A 100×300 page with no margins: the content box is 300 pt tall.</summary>
    private static readonly PageGeometry Geometry = new(100, 300, 0, 0, 0, 0);

    private static PageComposer Composer() => new(Geometry);

    private static ParagraphBlock Para(
        int lineCount, double lineHeight = 50, double spacingBefore = 0, double spacingAfter = 0,
        bool keepWithNext = false, bool keepLines = false, bool pageBreakBefore = false,
        string? text = null)
    {
        var lines = new List<LaidLine>();
        for (int i = 0; i < lineCount; i++)
            lines.Add(new LaidLine
            {
                Height = lineHeight,
                Fragments = text is null
                    ? []
                    : [new TextFragment(text, 0, 0, new FontSpec(null, false, false, 12, 0))],
            });

        return new ParagraphBlock
        {
            HeightPt = lineCount * lineHeight,
            SpacingBeforePt = spacingBefore,
            SpacingAfterPt = spacingAfter,
            Lines = lines,
            KeepWithNext = keepWithNext,
            KeepLines = keepLines,
            PageBreakBefore = pageBreakBefore,
        };
    }

    private static RuleBlock Rule(double height) => new() { HeightPt = height, WeightPt = height };

    // --- Flow ---

    [Fact]
    public void APage_break_paragraph_with_no_content_leaves_no_line_behind()
    {
        // A lone w:br page break: the break ends the page and the paragraph that
        // carried it places nothing at the top of the next one.
        var pages = Composer().Compose(
        [
            Para(2),
            new ParagraphBlock
            {
                PageBreakBefore = true,
                Lines = [new LaidLine { Height = 11 }],
            },
            Para(1),
        ]);

        Assert.Equal(2, pages.Count);
        var placement = Assert.Single(pages[1].Placements);
        Assert.Equal(0, placement.Y);
    }

    [Fact]
    public void APage_break_paragraph_with_content_still_places_its_content()
    {
        // The same break when the paragraph carries text after it: the content is
        // placed at the top of the next page, the break is not dropped.
        var pages = Composer().Compose(
        [
            Para(2),
            new ParagraphBlock
            {
                PageBreakBefore = true,
                HeightPt = 12,
                Lines = [new LaidLine { Height = 12, Fragments = [new TextFragment("after", 0, 0, new FontSpec(null, false, false, 12, 0))] }],
            },
        ]);

        Assert.Equal(2, pages.Count);
        var placement = Assert.Single(pages[1].Placements);
        Assert.Equal("after", Assert.Single(((ParagraphBlock)placement.Block).Lines[0].Fragments).Text);
    }

    [Fact]
    public void Content_that_fits_composes_one_page()
    {
        var pages = Composer().Compose([Para(2), Para(2)]);

        Assert.Single(pages);
        Assert.Equal(2, pages[0].Placements.Count);
        Assert.Equal(1, pages[0].PageNumber);
    }

    [Fact]
    public void ALine_that_would_cross_the_bottom_ends_the_page()
    {
        // Four 100 pt lines in a 300 pt box: three would stay and one move, but the
        // lone line at the top of the next page is a widow — the split moves up so
        // two lines stand over and two down.
        var pages = Composer().Compose([Para(4, 100)]);

        Assert.Equal(2, pages.Count);
        Assert.Equal(2, pages[0].Placements[0].LineCount);
        Assert.Equal(2, pages[1].Placements[0].LineCount);
    }

    [Fact]
    public void A_split_that_would_leave_one_line_at_the_bottom_moves_the_paragraph_whole()
    {
        // Two 100 pt paragraphs fill the first 200 pt; the third's first line fits at
        // 300 and its rest would follow — but a one-line bottom is an orphan, and the
        // 300 pt paragraph fits a blank page, so Word moves the whole thing.
        var pages = Composer().Compose([Para(2, 100), Para(3, 100)]);

        Assert.Equal(2, pages.Count);
        var moved = pages[1].Placements.Single();
        Assert.Equal(3, moved.LineCount);
        Assert.Equal(0, moved.Y);
    }

    [Fact]
    public void A_paragraph_too_short_to_split_two_and_two_moves_whole_when_it_fits()
    {
        // 100 pt used, then a three-line paragraph: two lines fit and the third would
        // stand alone at the top of the next page — a widow the paragraph cannot
        // afford to split against (three lines are not two and two), so the whole
        // paragraph moves and stands complete on the next page.
        var pages = Composer().Compose([Para(1, 100), Para(3, 100)]);

        Assert.Equal(2, pages.Count);
        var moved = pages[1].Placements.Single();
        Assert.Equal(3, moved.LineCount);
        Assert.Equal(0, moved.Y);
    }

    [Fact]
    public void A_paragraph_taller_than_a_page_splits_naturally_when_two_and_two_is_out_of_reach()
    {
        // 200 pt used, then a five-line paragraph (500 pt — taller than the page):
        // one line fits, the widow control cannot pull the split to two and two
        // without eating a placed run, and the paragraph cannot move whole, so the
        // line-level flow stands: the pages carry what they can.
        var pages = Composer().Compose([Para(2, 100), Para(5, 100)]);

        Assert.Equal(3, pages.Count);
        Assert.Equal(1, pages[0].Placements[1].LineCount); // the paragraph's first line
        Assert.Equal(2, pages[1].Placements[0].LineCount); // widow control: two down
        Assert.Equal(2, pages[2].Placements[0].LineCount); // the rest
    }

    [Fact]
    public void The_first_line_of_a_run_is_placed_even_when_it_overflows()
    {
        // A line taller than the page cannot loop forever: it is placed anyway.
        var pages = Composer().Compose([Para(1, 500)]);

        Assert.Single(pages);
        Assert.Equal(1, pages[0].Placements[0].LineCount);
        Assert.Equal(0, pages[0].Placements[0].Y);
    }

    [Fact]
    public void An_empty_document_is_one_blank_page()
    {
        var pages = Composer().Compose([]);

        Assert.Single(pages);
        Assert.Empty(pages[0].Placements);
    }

    // --- Hard breaks ---

    [Fact]
    public void APageBreakBefore_starts_a_new_page()
    {
        var pages = Composer().Compose(
        [
            Para(1, 100),
            Para(1, 100, pageBreakBefore: true, text: "after the break"),
            Para(1, 100),
        ]);

        Assert.Equal(2, pages.Count);
        Assert.Single(pages[0].Placements);
        Assert.Equal(2, pages[1].Placements.Count);
    }

    [Fact]
    public void ASection_break_is_a_hard_page_break()
    {
        var pages = Composer().Compose([Para(1, 100), new PageBreakBlock(), Para(1, 100)]);

        Assert.Equal(2, pages.Count);
        Assert.IsType<ParagraphBlock>(pages[1].Placements[0].Block);
    }

    [Fact]
    public void ATrailing_section_break_leaves_no_blank_page_behind_it()
    {
        var pages = Composer().Compose([Para(1, 100), new PageBreakBlock()]);

        Assert.Single(pages);
    }

    // --- Keep rules ---

    [Fact]
    public void KeepLines_moves_the_whole_paragraph_to_the_next_page()
    {
        // 250 pt used, a kept 100 pt paragraph cannot fit: the whole thing moves.
        var pages = Composer().Compose([Para(1, 250), Para(2, 50, keepLines: true)]);

        Assert.Equal(2, pages.Count);
        Assert.Equal(2, pages[1].Placements[0].LineCount);
    }

    [Fact]
    public void KeepWithNext_pulls_the_next_paragraph_along()
    {
        // p1 (100) + the kept pair p2/p3 (250) do not fit after p1, so the pair moves
        // together rather than splitting across the boundary.
        var pages = Composer().Compose(
        [
            Para(1, 100),
            Para(1, 100, keepWithNext: true),
            Para(1, 150),
        ]);

        Assert.Equal(2, pages.Count);
        Assert.Single(pages[0].Placements);
        Assert.Equal(2, pages[1].Placements.Count);
        Assert.Equal(0, pages[1].Placements[0].Y);
        Assert.Equal(100, pages[1].Placements[1].Y);
    }

    [Fact]
    public void AKept_group_taller_than_a_page_is_laid_out_anyway()
    {
        // The pair is 400 pt in a 300 pt page: Word lays it out anyway rather than
        // throwing, so the pair splits across the pages it needs.
        var pages = Composer().Compose(
        [
            Para(1, 100),
            Para(1, 200, keepWithNext: true),
            Para(1, 200),
        ]);

        Assert.Equal(3, pages.Count);
        Assert.Equal(200, pages[1].Placements[0].Block.HeightPt);
        Assert.Equal(200, pages[2].Placements[0].Block.HeightPt);
    }

    // --- Spacing ---

    [Fact]
    public void ASpaceBefore_is_dropped_at_the_top_of_a_page()
    {
        // p1 sits at the top with its space-before dropped; p2's 250 pt line cannot
        // fit after p1, and on the page it moves to its space-before is dropped too.
        var pages = Composer().Compose(
        [
            Para(1, 50, spacingBefore: 20),
            Para(1, 250, spacingBefore: 30),
        ]);

        Assert.Equal(2, pages.Count);
        Assert.Equal(0, pages[0].Placements[0].Y);
        Assert.Equal(0, pages[1].Placements[0].Y);
    }

    // --- Atomic blocks ---

    [Fact]
    public void ARule_that_does_not_fit_moves_to_the_next_page()
    {
        var pages = Composer().Compose([Para(1, 250), Rule(100)]);

        Assert.Equal(2, pages.Count);
        Assert.IsType<RuleBlock>(pages[1].Placements[0].Block);
        Assert.Equal(0, pages[1].Placements[0].Y);
    }

    [Fact]
    public void ABlock_taller_than_a_page_is_placed_anyway()
    {
        var pages = Composer().Compose([Rule(500)]);

        Assert.Single(pages);
        Assert.Equal(0, pages[0].Placements[0].Y);
    }

    [Fact]
    public void ATable_flows_its_rows_as_the_atomic_break_unit()
    {
        // Four 100 pt rows in a 300 pt page: three stay, the fourth moves — the row is
        // the unit the table breaks on.
        var table = new TableBlock
        {
            HeightPt = 400,
            Table = new LaidTable
            {
                Rows = [Row(100), Row(100), Row(100), Row(100)],
            },
        };

        var pages = Composer().Compose([table]);

        Assert.Equal(2, pages.Count);
        Assert.Equal(3, pages[0].Placements.Count);
        Assert.Equal(1, pages[1].Placements.Count);
    }

    [Fact]
    public void ARepeat_header_reprints_on_the_continuation_page()
    {
        var table = new TableBlock
        {
            HeightPt = 400,
            Table = new LaidTable
            {
                HasRepeatHeader = true,
                Rows = [Row(100), Row(100), Row(100), Row(100)],
            },
        };

        var pages = Composer().Compose([table]);

        // Page 2 carries the reprinted header above the row that did not fit.
        Assert.Equal(2, pages.Count);
        Assert.Equal(2, pages[1].Placements.Count);
        Assert.Equal(0, pages[1].Placements[0].FirstLine); // the header, reprinted
        Assert.Equal(3, pages[1].Placements[1].FirstLine); // the row that moved
    }

    // --- Sections ---

    [Fact]
    public void A_break_carries_the_next_sections_geometry_and_chrome()
    {
        // A document that mixes portrait and landscape: the break states the next
        // section's box and chrome, and the pages after it are begun at them — the
        // pages before it keep the geometry and chrome the flow began on.
        var landscape = new PageGeometry(300, 100, 0, 0, 0, 0);
        var header = new PageChrome(ChromeAlignment.Center, [new ChromeItem("Top", ChromeField.None)]);
        var footer = new PageChrome(ChromeAlignment.Right, [new ChromeItem("Bottom", ChromeField.None)]);

        var pages = Composer().Compose(
        [
            Para(2),
            new PageBreakBlock { Geometry = landscape, Header = header, Footer = footer },
            Para(2),
        ]);

        Assert.Equal(2, pages.Count);
        Assert.Equal(100, pages[0].Geometry.WidthPt);
        Assert.Equal(300, pages[0].Geometry.HeightPt);
        Assert.Null(pages[0].Header);
        Assert.Null(pages[0].Footer);
        Assert.Equal(300, pages[1].Geometry.WidthPt);
        Assert.Equal(100, pages[1].Geometry.HeightPt);
        Assert.Same(header, pages[1].Header);
        Assert.Same(footer, pages[1].Footer);
    }

    [Fact]
    public void A_break_that_states_nothing_keeps_the_flow_s_section()
    {
        // A bare page break states no section of its own: the pages after it are
        // begun at the same geometry and under the same chrome — the way a section
        // that states no w:pgSz keeps the document's.
        var pages = Composer().Compose(
        [
            Para(1),
            new PageBreakBlock(),
            Para(1),
        ]);

        Assert.Equal(2, pages.Count);
        Assert.Equal(100, pages[1].Geometry.WidthPt);
        Assert.Equal(300, pages[1].Geometry.HeightPt);
        Assert.Null(pages[1].Header);
    }

    private static LaidRow Row(double height) => new() { Height = height };
}