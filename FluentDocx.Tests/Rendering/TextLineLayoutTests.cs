using FluentDocx.Model;
using FluentDocx.Rendering;

namespace FluentDocx.Tests.Rendering;

/// <summary>
/// The line wrapper's geometry, measured against a deterministic text measurer so the
/// expected break positions are exact rather than "close to". The real Skia measurer is
/// exercised by <see cref="SkiaTextMeasurerTests"/>; these tests pin the *rules*, which
/// are what a future text engine has to reproduce.
/// </summary>
public sealed class TextLineLayoutTests
{
    /// <summary>
    /// Half an em per character: a 10 pt face advances 5 pt a character, so
    /// "hello world" is 55 pt and breaks at the space when the width is under it.
    /// </summary>
    private static readonly ITextMeasurer Fixed = new FixedWidthMeasurer(0.5);

    private static readonly TextLineLayout Layout = new(Fixed);

    private static FontSpec Font(double size = 10, double tracking = 0) =>
        new(FamilyName: null, Bold: false, Italic: false, SizePt: size, Tracking: tracking);

    private static ResolvedRun Run(string text, FontSpec? font = null) =>
        new() { Text = text, Font = font ?? Font() };

    private static TextLayoutOptions Options(double width = 100) =>
        new() { Width = width };

    // --- Wrapping ---

    [Fact]
    public void Wrap_keeps_text_that_fits_on_one_line()
    {
        var lines = Layout.LayOut([Run("hello world")], Options(width: 100));

        Assert.Single(lines);
        Assert.Equal("hello world", string.Concat(lines[0].Fragments.Select(f => f.Text)));
    }

    [Fact]
    public void Wrap_breaks_at_a_space_that_does_not_fit()
    {
        // 11 characters at 5 pt = 55 pt; "hello world" needs 55, "hello" is 25 and
        // " world" is 30. At 50 pt the second word cannot follow on the first line.
        var lines = Layout.LayOut([Run("hello world")], Options(width: 50));

        Assert.Equal(2, lines.Count);
        Assert.Equal("hello", string.Concat(lines[0].Fragments.Select(f => f.Text)));
        Assert.Equal("world", string.Concat(lines[1].Fragments.Select(f => f.Text)));
    }

    [Fact]
    public void Wrap_splits_a_single_word_that_is_too_long_for_the_width()
    {
        // No space to break at: "aaaaaaaaaa" (50 pt) must still be cut at the width.
        var lines = Layout.LayOut([Run("aaaaaaaaaa")], Options(width: 25));

        Assert.Equal(2, lines.Count);
        Assert.Equal("aaaaa", string.Concat(lines[0].Fragments.Select(f => f.Text)));
        Assert.Equal("aaaaa", string.Concat(lines[1].Fragments.Select(f => f.Text)));
    }

    [Fact]
    public void Wrap_keeps_a_run_that_spans_a_break_split_across_two_lines()
    {
        // Two runs of five characters each, 25 pt wide: the break falls between them.
        var lines = Layout.LayOut(
            [Run("aaaaa"), Run("bbbbb")], Options(width: 25));

        Assert.Equal(2, lines.Count);
        Assert.Equal("aaaaa", string.Concat(lines[0].Fragments.Select(f => f.Text)));
        Assert.Equal("bbbbb", string.Concat(lines[1].Fragments.Select(f => f.Text)));
    }

    [Fact]
    public void Wrap_does_not_lead_a_line_with_the_space_it_broke_on()
    {
        // The space a wrap consumed must not reappear at the head of the next line,
        // or every wrapped line after the first starts 5 pt late.
        var lines = Layout.LayOut(
            [Run("aa bb cc dd")], Options(width: 25));

        Assert.Equal(2, lines.Count);
        Assert.Equal("aa bb", string.Concat(lines[0].Fragments.Select(f => f.Text)));
        Assert.Equal("cc dd", string.Concat(lines[1].Fragments.Select(f => f.Text)));
    }

    [Fact]
    public void A_manual_break_stands_its_line_at_the_break_runs_own_face()
    {
        // Word gives the break's run a line box on the line it stands on: a leading
        // break's blank line stands at the break's face — 20 pt here — not at the
        // paragraph mark's face the inkless fallback stands at. The CV's break runs
        // (Arial Unicode MS at 11 pt) are what exposed it: the engine stood those
        // blank lines short of the Word page by the break face's extra height.
        var options = Options(width: 100) with { EmptyLineFont = Font(10) };
        var lines = Layout.LayOut(
            [Run("\n", Font(20)), Run("x", Font(10))], options);

        Assert.Equal(2, lines.Count);
        Assert.Equal(20, lines[0].Height, precision: 6);
        Assert.Equal(10, lines[1].Height, precision: 6);
    }

    // --- Tracking ---

    [Fact]
    public void Tracking_widens_the_advance_so_text_wraps_earlier()
    {
        // Four characters at 10 pt with 5 pt of tracking: each advances 10 pt, so
        // "abcd" is 40 pt and will not fit a 30 pt line.
        var tracked = Font(size: 10, tracking: 5);
        var lines = Layout.LayOut([Run("abcd", tracked)], Options(width: 30));

        Assert.Equal(2, lines.Count);
    }

    [Fact]
    public void Tracking_does_not_change_the_width_of_text_that_already_fits()
    {
        var tracked = Font(size: 10, tracking: 5);
        var lines = Layout.LayOut([Run("ab", tracked)], Options(width: 100));

        Assert.Single(lines);
        Assert.Equal(0, lines[0].Fragments[0].X);
    }

    // --- Shaping ---

    /// <summary>
    /// The same box, laid out by a shaping-aware engine: the kerned pair enters the
    /// advance, so the break moves to where the shaper puts it.
    /// </summary>
    private static readonly TextLineLayout ShapingLayout = new(new KerningMeasurer());

    [Fact]
    public void A_shaped_word_keeps_the_line_whole_where_the_additive_engine_broke_it()
    {
        // "AV AV" is 25 pt at 5 pt a character; shaped, its two AV pairs kern to
        // 23. At 23 pt the shaping-aware engine keeps both words on one line; the
        // additive engine breaks at the space — the break moved, as Word's shaper
        // moves it.
        var lines = ShapingLayout.LayOut([Run("AV AV")], Options(width: 23));

        Assert.Single(lines);
        Assert.Equal("AV AV", string.Concat(lines[0].Fragments.Select(f => f.Text)));
    }

    [Fact]
    public void The_additive_engine_breaks_the_same_text_at_the_same_width()
    {
        // The same 23 pt box, measured additively: 25 pt do not fit, and the line
        // breaks at the space — the break the shaping-aware test above moved past.
        var lines = Layout.LayOut([Run("AV AV")], Options(width: 23));

        Assert.Equal(2, lines.Count);
        Assert.Equal("AV", string.Concat(lines[0].Fragments.Select(f => f.Text)));
        Assert.Equal("AV", string.Concat(lines[1].Fragments.Select(f => f.Text)));
    }

    [Fact]
    public void A_word_too_long_for_the_width_is_cut_at_its_shaped_marginals()
    {
        // "AVAVAV" is 30 pt additive, 27 shaped. At 24 the shaping-aware engine
        // cuts after the fifth character (23 pt — two whole pairs and a kerned A);
        // the additive engine cuts after the fourth (20 pt; the fifth would make
        // 25, which does not fit).
        var lines = ShapingLayout.LayOut([Run("AVAVAV")], Options(width: 24));

        Assert.Equal(2, lines.Count);
        Assert.Equal("AVAVA", string.Concat(lines[0].Fragments.Select(f => f.Text)));
        Assert.Equal("V", string.Concat(lines[1].Fragments.Select(f => f.Text)));
    }

    [Fact]
    public void The_additive_engine_cuts_the_same_word_earlier_at_the_same_width()
    {
        var lines = Layout.LayOut([Run("AVAVAV")], Options(width: 24));

        Assert.Equal(2, lines.Count);
        Assert.Equal("AVAV", string.Concat(lines[0].Fragments.Select(f => f.Text)));
        Assert.Equal("AV", string.Concat(lines[1].Fragments.Select(f => f.Text)));
    }

    // --- Super/subscript ---

    [Fact]
    public void Superscript_scales_the_size_and_raises_the_baseline()
    {
        var run = new ResolvedRun
        {
            Text = "x",
            Font = Font(size: 20),
            VerticalText = WordVerticalTextAlignment.Superscript,
        };

        var line = Layout.LayOut([run], Options()).Single();
        var fragment = line.Fragments.Single();

        Assert.Equal(13, fragment.Font.SizePt, precision: 6);          // 20 * 0.65
        Assert.Equal(-20 / 3.0, fragment.Baseline, precision: 6);     // a third of an em up
    }

    [Fact]
    public void Subscript_lowers_the_baseline()
    {
        var run = new ResolvedRun
        {
            Text = "x",
            Font = Font(size: 20),
            VerticalText = WordVerticalTextAlignment.Subscript,
        };

        var line = Layout.LayOut([run], Options()).Single();

        Assert.Equal(20 / 5.0, line.Fragments.Single().Baseline, precision: 6);
    }

    [Fact]
    public void Normal_text_sits_on_the_baseline()
    {
        var line = Layout.LayOut([Run("x")], Options()).Single();

        Assert.Equal(0, line.Fragments.Single().Baseline);
    }

    // --- Line height ---

    [Fact]
    public void Line_height_is_the_tallest_font_on_the_line()
    {
        // The fixed measurer reports 0.5 em, so a 10 pt face stands 10 pt tall and a
        // 20 pt face 20 pt. Word's single spacing is the tallest font on the line.
        var lines = Layout.LayOut(
            [Run("small", Font(size: 10)), Run("big", Font(size: 20))], Options());

        Assert.Equal(20, lines.Single().Height, precision: 6);
    }

    [Fact]
    public void Multiple_line_spacing_scales_the_natural_height()
    {
        var options = Options() with { LineSpacing = 2.0 };

        var lines = Layout.LayOut([Run("text", Font(size: 10))], options);

        Assert.Equal(20, lines[0].Height, precision: 6);
    }

    [Fact]
    public void Exactly_line_spacing_pins_the_height()
    {
        // A 20 pt face under a 12 pt "exactly" rule is drawn at 12 pt of line height —
        // Word clips the overflow rather than growing the line.
        var options = Options() with
        {
            LineSpacing = 12,
            LineSpacingRule = WordLineSpacingRule.Exactly,
        };

        var lines = Layout.LayOut([Run("text", Font(size: 20))], options);

        Assert.Equal(12, lines[0].Height, precision: 6);
    }

    [Fact]
    public void At_least_line_spacing_floors_the_height()
    {
        var options = Options() with
        {
            LineSpacing = 40,
            LineSpacingRule = WordLineSpacingRule.AtLeast,
        };

        var lines = Layout.LayOut([Run("text", Font(size: 10))], options);

        Assert.Equal(40, lines[0].Height, precision: 6);
    }

    [Fact]
    public void At_least_line_spacing_leaves_a_taller_natural_height_alone()
    {
        var options = Options() with
        {
            LineSpacing = 5,
            LineSpacingRule = WordLineSpacingRule.AtLeast,
        };

        var lines = Layout.LayOut([Run("text", Font(size: 20))], options);

        Assert.Equal(20, lines[0].Height, precision: 6);
    }

    [Fact]
    public void Multiple_line_spacing_without_a_rule_reads_as_a_multiple()
    {
        // The D3.2 reading: a bare LineSpacing value is a multiple, not a height.
        var options = Options() with { LineSpacing = 1.5 };

        var lines = Layout.LayOut([Run("text", Font(size: 10))], options);

        Assert.Equal(15, lines[0].Height, precision: 6);
    }

    [Fact]
    public void A_single_spaced_line_carries_the_line_gap()
    {
        // Word's single spacing stands at the face's full line height — ascent,
        // descent and the line gap — not at ascent plus descent alone: a line at
        // the two would be tighter than the page Word shows.
        var layout = new TextLineLayout(new FixedWidthMeasurer(0.5, leadingEm: 0.22));

        var lines = layout.LayOut([Run("text", Font(size: 10))], Options());

        Assert.Equal(12.2, lines.Single().Height, precision: 6);
    }

    // --- Tabs ---

    [Fact]
    public void Atab_advances_to_the_default_grid_when_no_stops_are_stated()
    {
        // Word's default tab interval is half an inch: 36 pt.
        var lines = Layout.LayOut([Run("a\tb")], Options(width: 1000));

        Assert.Equal(36, lines[0].Fragments.Single(f => f.Text == "b").X, precision: 6);
    }

    [Fact]
    public void A_stated_tab_stop_is_used_instead_of_the_default_grid()
    {
        var withStop = new TextLayoutOptions
        {
            Width = 1000,
            TabStops = [new WordTabStop(120, WordTabAlignment.Left)],
        };

        var lines = Layout.LayOut([Run("a\tb")], withStop);

        Assert.Equal(120, lines[0].Fragments.Single(f => f.Text == "b").X, precision: 6);
    }

    [Fact]
    public void A_right_aligned_tab_stop_ends_the_text_at_the_stop()
    {
        var options = new TextLayoutOptions
        {
            Width = 1000,
            TabStops = [new WordTabStop(100, WordTabAlignment.Right)],
        };

        // "bb" is 10 pt wide at 10 pt; the tabbed text ends at 100, so it starts at 90.
        var lines = Layout.LayOut([Run("a\tbb")], options);

        Assert.Equal(90, lines[0].Fragments.Single(f => f.Text == "bb").X, precision: 6);
    }

    [Fact]
    public void A_center_aligned_tab_stop_centers_the_text_on_the_stop()
    {
        var options = new TextLayoutOptions
        {
            Width = 1000,
            TabStops = [new WordTabStop(100, WordTabAlignment.Center)],
        };

        // "bbbb" is 20 pt wide and centres on 100, so it starts at 90.
        var lines = Layout.LayOut([Run("a\tbbbb")], options);

        Assert.Equal(90, lines[0].Fragments.Single(f => f.Text == "bbbb").X, precision: 6);
    }

    [Fact]
    public void Repeated_tabs_advance_one_stop_each_time()
    {
        var lines = Layout.LayOut([Run("a\t\t\tb")], Options(width: 1000));

        Assert.Equal(108, lines[0].Fragments.Single(f => f.Text == "b").X, precision: 6);
    }

    // --- Alignment ---

    [Fact]
    public void Center_alignment_insets_every_line_by_half_the_leftover()
    {
        var options = Options(width: 100) with { Alignment = WordAlignment.Center };

        var lines = Layout.LayOut([Run("hello")], options);

        // "hello" is 25 pt in a 100 pt line: 37.5 pt of slack, half of it on each side.
        Assert.Equal(37.5, lines[0].Fragments[0].X, precision: 6);
    }

    [Fact]
    public void Right_alignment_pushes_the_line_to_the_right_margin()
    {
        var options = Options(width: 100) with { Alignment = WordAlignment.Right };

        var lines = Layout.LayOut([Run("hello")], options);

        Assert.Equal(75, lines[0].Fragments[0].X, precision: 6);
    }

    [Fact]
    public void Justify_is_recorded_as_left_for_now()
    {
        // The plan records justified alignment as deferred; it must not silently
        // disappear, so it lays out as left and the limitation stays written down.
        var options = Options(width: 100) with { Alignment = WordAlignment.Justify };

        var lines = Layout.LayOut([Run("hello")], options);

        Assert.Equal(0, lines[0].Fragments[0].X);
    }

    // --- Indents ---

    [Fact]
    public void A_left_indent_shifts_the_whole_line()
    {
        var options = Options(width: 100) with { LeftIndent = 20 };

        var lines = Layout.LayOut([Run("hello")], options);

        Assert.Equal(20, lines[0].Fragments[0].X);
    }

    [Fact]
    public void A_first_line_indent_moves_only_the_first_line()
    {
        // A 50 pt box with 25 pt of first-line indent: the first line holds "aa bb"
        // and the rest starts back at the margin.
        var options = Options(width: 50) with { FirstLineIndent = 25 };

        var lines = Layout.LayOut([Run("aa bb cc dd")], options);

        Assert.Equal(25, lines[0].Fragments[0].X);
        Assert.Equal(0, lines[1].Fragments[0].X);
    }

    // --- Baseline ---

    [Fact]
    public void The_baseline_sits_at_the_tallest_faces_ascent()
    {
        // The fixed measurer reports 0.8 em of ascent, so a 10 pt and a 20 pt face
        // stand 8 and 16 pt above the baseline: the taller one decides where the line's
        // baseline sits.
        var lines = Layout.LayOut(
            [Run("small", Font(size: 10)), Run("big", Font(size: 20))], Options());

        Assert.Equal(16, lines.Single().Baseline, precision: 6);
    }

    [Fact]
    public void A_spacing_rule_scales_the_height_without_moving_the_baseline()
    {
        // Multiple 2.0 doubles a 10 pt line to 20 pt; the baseline stays at the
        // natural 8 pt and the extra space falls below the text.
        var options = Options() with { LineSpacing = 2.0 };

        var lines = Layout.LayOut([Run("text", Font(size: 10))], options);

        Assert.Equal(20, lines[0].Height, precision: 6);
        Assert.Equal(8, lines[0].Baseline, precision: 6);
    }

    [Fact]
    public void An_empty_line_sits_at_zero()
    {
        var lines = Layout.LayOut([], Options());

        Assert.Single(lines);
        Assert.Equal(0, lines[0].Baseline, precision: 6);
    }

    [Fact]
    public void ATab_stop_is_absolute_a_hanging_first_line_does_not_move_it()
    {
        // The marker hangs at the first-line origin (18) while the stop is an absolute
        // position in the text column (36): the text lands at 36, not at origin+36.
        var lines = Layout.LayOut(
            [Run("x\ty", Font())],
            Options() with
            {
                LeftIndent = 36,
                FirstLineIndent = -18,
                TabStops = [new WordTabStop(36, WordTabAlignment.Left)],
            });

        // Positioned from the page's text column: the marker at the line origin (18),
        // the text at the stop's absolute position (36).
        var fragments = lines[0].Fragments;

        Assert.Equal(18, fragments[0].X, precision: 6);
        Assert.Equal(36, fragments[1].X, precision: 6);
    }

    [Fact]
    public void An_empty_paragraph_with_a_stated_mark_face_stands_at_one_of_its_lines()
    {
        // Word shows an empty paragraph as one line of the paragraph mark's face —
        // the blank lines between the sections of a document.
        var options = Options() with { EmptyLineFont = Font(size: 12) };

        var lines = Layout.LayOut([], options);

        var line = Assert.Single(lines);
        Assert.Equal(12, line.Height, precision: 6);
        Assert.Equal(9.6, line.Baseline, precision: 6);
        Assert.Empty(line.Fragments);
    }

    [Fact]
    public void The_empty_paragraphs_line_takes_its_spacing_rule()
    {
        var options = Options() with { EmptyLineFont = Font(size: 12), LineSpacing = 1.5 };

        var lines = Layout.LayOut([], options);

        Assert.Equal(18, Assert.Single(lines).Height, precision: 6);
    }

    [Fact]
    public void A_trailing_space_run_ends_the_paragraph_and_stands_no_mark_line()
    {
        // Word drops a space run at the paragraph's end with the wrap: the trailing
        // space stands on the last text line and no blank line follows it. The CV's
        // "Contexte technique :" paragraphs — text plus a lone space run — showed the
        // blank line otherwise, and a paragraph too tall by one line.
        var lines = Layout.LayOut([Run("Contexte technique :"), Run(" ")], Options());

        var line = Assert.Single(lines);
        Assert.Equal("Contexte technique :", line.Fragments.Single().Text);
    }

    // --- Decorations ---

    [Fact]
    public void Runs_sharing_font_and_decorations_merge_into_one_fragment()
    {
        var lines = Layout.LayOut([Run("aa"), Run("bb")], Options());

        Assert.Single(lines.Single().Fragments);
        Assert.Equal("aabb", lines.Single().Fragments.Single().Text);
    }

    [Fact]
    public void A_change_of_decoration_splits_the_fragment_even_under_one_font()
    {
        var black = new ResolvedRun { Text = "aa", Font = Font(), Decorations = RunDecorations.None };
        var blue = new ResolvedRun
        {
            Text = "bb",
            Font = Font(),
            Decorations = RunDecorations.None with { Color = WordColor.Blue },
        };

        var line = Layout.LayOut([black, blue], Options()).Single();

        Assert.Equal(2, line.Fragments.Count);
        Assert.Equal("aa", line.Fragments[0].Text);
        Assert.Null(line.Fragments[0].Decorations.Color);
        Assert.Equal(WordColor.Blue, line.Fragments[1].Decorations.Color);
    }

    [Fact]
    public void Decorations_ride_the_fragments_through_a_wrap()
    {
        var underlined = new ResolvedRun
        {
            Text = "aa bb cc",
            Font = Font(),
            Decorations = RunDecorations.None with
            {
                Underline = true,
                UnderlineStyle = WordUnderline.Single,
            },
        };

        var lines = Layout.LayOut([underlined], Options(width: 15));

        Assert.NotEmpty(lines);
        Assert.All(lines.SelectMany(line => line.Fragments), fragment =>
        {
            Assert.True(fragment.Decorations.Underline);
            Assert.Equal(WordUnderline.Single, fragment.Decorations.UnderlineStyle);
        });
    }
}

/// <summary>
/// A measurer with a known, linear advance: every character costs
/// <paramref name="emPerCharacter"/> of the font size, plus the font's tracking. It makes
/// the expected break positions exact, which a real font's kerning would not. Its vertical
/// metrics are Word-like proportions — 0.8 em of ascent over 0.2 em of descent — so the
/// natural line height equals the font size, the value the height tests pin. The optional
/// <paramref name="leadingEm"/> adds the line gap Word's single spacing carries between
/// lines, so a test can pin a line taller than ascent plus descent.
/// </summary>
internal sealed class FixedWidthMeasurer(double emPerCharacter, double leadingEm = 0) : ITextMeasurer
{
    public double MeasureWidth(FontSpec spec, string text) =>
        text.Length * (spec.SizePt * emPerCharacter + spec.Tracking);

    public double MeasureAscent(FontSpec spec) => spec.SizePt * 0.8;

    public double MeasureDescent(FontSpec spec) => spec.SizePt * 0.2;

    public double MeasureLineHeight(FontSpec spec) => spec.SizePt * (1.0 + leadingEm);
}

/// <summary>
/// A shaping-aware deterministic measurer: half an em per character, minus one point
/// for every "AV" pair — the kerned pair's advance is the whole pair's number, the
/// way HarfBuzz gives it. Its vertical metrics are <see cref="FixedWidthMeasurer"/>'s,
/// so a test that swaps the measurer isolates the shaping and nothing else.
/// </summary>
internal sealed class KerningMeasurer : ITextMeasurer
{
    public double MeasureWidth(FontSpec spec, string text)
    {
        int pairs = 0;
        for (int i = 0; i + 1 < text.Length; i++)
            if (text[i] == 'A' && text[i + 1] == 'V')
                pairs++;

        return text.Length * (spec.SizePt * 0.5 + spec.Tracking) - pairs;
    }

    public double MeasureAscent(FontSpec spec) => spec.SizePt * 0.8;

    public double MeasureDescent(FontSpec spec) => spec.SizePt * 0.2;

    public double MeasureLineHeight(FontSpec spec) => spec.SizePt;
}