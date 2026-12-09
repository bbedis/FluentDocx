using FluentDocx.Model;
using FluentDocx.Rendering;

namespace FluentDocx.Tests.Rendering;

/// <summary>
/// The table algorithm against the deterministic measurer: the grid, the spans, the
/// merges, the margins and the alignment are all exact numbers here, so the expected
/// geometry is pinned rather than approximated. A 12 pt face under the fixed measurer
/// stands 12 pt tall and advances 6 pt a character, so "ab" is one 12 pt line.
/// </summary>
public sealed class TableLayoutTests
{
    private static readonly ITextMeasurer Fixed = new FixedWidthMeasurer(0.5);
    private static readonly IReadOnlyDictionary<string, WordStyle> NoStyles =
        new Dictionary<string, WordStyle>();

    private static TableLayout Layout() => new(Fixed, NoStyles);

    // --- Grid ---

    [Fact]
    public void An_unstated_width_splits_the_content_box_equally()
    {
        var table = new WordTable();
        table.AddRow("a", "b");

        var laid = Layout().LayOut(table, contentWidth: 200);

        Assert.Equal(200, laid.Width, precision: 6);
        Assert.Equal(2, laid.Rows[0].Cells.Count);
        Assert.Equal(100, laid.Rows[0].Cells[0].Width, precision: 6);
        Assert.Equal(100, laid.Rows[0].Cells[1].Width, precision: 6);
        Assert.Equal(0, laid.Rows[0].Cells[0].X, precision: 6);
        Assert.Equal(100, laid.Rows[0].Cells[1].X, precision: 6);
    }

    [Fact]
    public void A_stated_width_wins_over_the_equal_split()
    {
        var table = new WordTable();
        table.ColumnWidths(80, 120);
        table.AddRow("a", "b");

        var laid = Layout().LayOut(table, contentWidth: 200);

        Assert.Equal(80, laid.Rows[0].Cells[0].Width, precision: 6);
        Assert.Equal(120, laid.Rows[0].Cells[1].Width, precision: 6);
        Assert.Equal(200, laid.Width, precision: 6);
    }

    [Fact]
    public void ARow_is_as_tall_as_its_tallest_cell_plus_its_margins_and_paragraph_spacing()
    {
        var table = new WordTable();
        table.AddRow(row => row.AddCell(cell => cell.Elements.Add(
            new WordParagraph("tall") { SpacingBefore = 5, SpacingAfter = 3 })));

        var laid = Layout().LayOut(table, contentWidth: 200);

        // One line at the fixed measurer's 1.0 em of the 11 pt default face, plus the
        // spacing the paragraph states: Word's row height carries the spacing with
        // the lines, and the cell margins default to none top and bottom.
        Assert.Equal(19, laid.Rows[0].Height, precision: 6);
    }

    [Fact]
    public void A_stated_grid_wider_than_the_content_is_scaled_down_to_it()
    {
        var table = new WordTable();
        table.ColumnWidths(400, 200); // a 600 pt grid in a 300 pt box
        table.AddRow("a", "b");

        var laid = Layout().LayOut(table, contentWidth: 300);

        // Word keeps the table inside the text column: the grid scales by the
        // same factor on every column, so the proportions survive.
        Assert.Equal(300, laid.Width, precision: 6);
        Assert.Equal(200, laid.Rows[0].Cells[0].Width, precision: 6);
        Assert.Equal(100, laid.Rows[0].Cells[1].Width, precision: 6);
    }

    [Fact]
    public void A_stated_width_that_does_not_match_the_grid_falls_back_to_the_split()
    {
        var table = new WordTable();
        table.ColumnWidths(80); // one stated, two columns
        table.AddRow("a", "b");

        var laid = Layout().LayOut(table, contentWidth: 200);

        Assert.Equal(100, laid.Rows[0].Cells[0].Width, precision: 6);
        Assert.Equal(100, laid.Rows[0].Cells[1].Width, precision: 6);
    }

    // --- Row height ---

    [Fact]
    public void ARow_is_as_tall_as_its_tallest_cell_plus_its_margins()
    {
        var table = new WordTable();
        table.AddRow(row =>
        {
            row.AddCell("ab");                                       // a 12 pt line
            row.AddCell(c => { c.Text = "ab"; c.FontSize = 20; });  // a 20 pt line
        });

        var laid = Layout().LayOut(table, contentWidth: 200);

        // The tallest cell decides: a 20 pt face stands 20 pt tall under the fixed
        // measurer, and the default zero vertical margins add nothing.
        Assert.Equal(20, laid.Rows[0].Height, precision: 6);
    }

    [Fact]
    public void ARow_is_never_shorter_than_its_stated_height()
    {
        var table = new WordTable();
        table.AddRow(row => row.AddCell("ab").RowHeight = 40);

        var laid = Layout().LayOut(table, contentWidth: 200);

        Assert.Equal(40, laid.Rows[0].Height, precision: 6);
    }

    [Fact]
    public void The_default_cell_margins_are_word_s_zero_vertical_and_5_4_side()
    {
        var table = new WordTable();
        table.AddRow("ab");

        var laid = Layout().LayOut(table, contentWidth: 200);
        var cell = laid.Rows[0].Cells[0];

        // The content is inset 5.4 pt from the left, and the row stands the content's
        // own 11 pt (the Word-Normal default) — zero vertical margins add nothing.
        Assert.Equal(5.4, cell.ContentOffsetX, precision: 6);
        Assert.Equal(0, cell.ContentOffsetY, precision: 6);
        Assert.Equal(11, laid.Rows[0].Height, precision: 6);
    }

    [Fact]
    public void A_stated_cell_margin_is_honoured()
    {
        var table = new WordTable
        {
            CellMargins = new WordCellMargins { Top = 3, Bottom = 4, Left = 6, Right = 7 },
        };
        table.AddRow("ab");

        var laid = Layout().LayOut(table, contentWidth: 200);

        Assert.Equal(6, laid.Rows[0].Cells[0].ContentOffsetX, precision: 6);
        Assert.Equal(3, laid.Rows[0].Cells[0].ContentOffsetY, precision: 6);
        // 11 pt of content plus the 3 and 4 pt margins.
        Assert.Equal(18, laid.Rows[0].Height, precision: 6);
    }

    // --- Spans ---

    [Fact]
    public void A_col_span_cell_spans_the_combined_width()
    {
        var table = new WordTable();
        table.AddRow(row => row.AddCell(c => c.ColSpan = 2)); // spans both columns
        table.AddRow("a", "b");

        var laid = Layout().LayOut(table, contentWidth: 300);

        // Two columns of 150: the spanned cell fills both, the row below splits them.
        Assert.Single(laid.Rows[0].Cells);
        Assert.Equal(300, laid.Rows[0].Cells[0].Width, precision: 6);
        Assert.Equal(2, laid.Rows[0].Cells[0].ColSpan);
        Assert.Equal(150, laid.Rows[1].Cells[0].Width, precision: 6);
        Assert.Equal(150, laid.Rows[1].Cells[1].Width, precision: 6);
    }

    [Fact]
    public void A_row_span_anchor_makes_the_rows_below_carry_continuations()
    {
        var table = new WordTable();
        table.AddRow(row =>
        {
            row.AddCell(c => { c.Text = "merged"; c.RowSpan = 2; }); // anchors column 0
            row.AddCell("right");
        });
        table.AddRow("below"); // flows into column 1, the merge does not cover it

        var laid = Layout().LayOut(table, contentWidth: 200);

        Assert.Equal(2, laid.Rows.Count);
        // The second row's covered column carries a continuation with no content and no
        // borders; its own cell flows into the column the merge does not cover.
        Assert.Equal(2, laid.Rows[1].Cells.Count);
        Assert.True(laid.Rows[1].Cells[0].IsContinuation);
        Assert.Empty(laid.Rows[1].Cells[0].Content);
        Assert.Equal(WordBorder.None, laid.Rows[1].Cells[0].Top.Style);
        Assert.Equal("below", string.Concat(
            laid.Rows[1].Cells[1].Content
                .OfType<ParagraphBlock>()
                .SelectMany(p => p.Lines)
                .SelectMany(l => l.Fragments)
                .Select(f => f.Text)));
    }

    // --- Alignment and frame ---

    [Fact]
    public void ACentred_table_sits_half_the_leftover_from_each_side()
    {
        var table = new WordTable { Alignment = WordTableAlignment.Center };
        table.ColumnWidths(100, 100);
        table.AddRow("a", "b");

        var laid = Layout().LayOut(table, contentWidth: 300);

        Assert.Equal(50, laid.TableX, precision: 6);
    }

    [Fact]
    public void ARight_aligned_table_sits_at_the_right_margin()
    {
        var table = new WordTable { Alignment = WordTableAlignment.Right };
        table.ColumnWidths(100, 100);
        table.AddRow("a", "b");

        var laid = Layout().LayOut(table, contentWidth: 300);

        Assert.Equal(100, laid.TableX, precision: 6);
    }

    [Fact]
    public void The_frame_and_inside_lines_carry_the_tables_own_borders()
    {
        var table = new WordTable();
        table.Borders(WordBorder.Single, WordColor.Red);
        table.AddRow("a", "b");

        var laid = Layout().LayOut(table, contentWidth: 200);

        Assert.Equal(WordBorder.Single, laid.Top.Style);
        Assert.Equal(WordBorder.Single, laid.Left.Style);
        Assert.Equal(WordBorder.Single, laid.Bottom.Style);
        Assert.Equal(WordBorder.Single, laid.Right.Style);
        Assert.Equal(WordBorder.Single, laid.InsideHorizontal.Style);
        Assert.Equal(WordBorder.Single, laid.InsideVertical.Style);
        Assert.Equal("FF0000", laid.Top.Color!.Hex);
    }

    [Fact]
    public void A_cell_shading_and_border_carry_through()
    {
        var table = new WordTable();
        table.AddRow(row => row.AddCell(c =>
        {
            c.Text = "shaded";
            c.ShadeColor = WordColor.FromRgb(255, 255, 0);
            c.Borders(WordBorderSide.Top, WordBorder.Thick, WordColor.Blue);
        }));

        var laid = Layout().LayOut(table, contentWidth: 200);
        var cell = laid.Rows[0].Cells[0];

        Assert.Equal("FFFF00", cell.ShadeColor!.Hex);
        Assert.Equal(WordBorder.Thick, cell.Top.Style);
        Assert.Equal("0000FF", cell.Top.Color!.Hex);
        Assert.Equal(WordBorder.None, cell.Left.Style); // a side never named has no line
    }

    [Fact]
    public void A_repeat_header_flag_carries_through()
    {
        var table = new WordTable();
        table.RepeatHeader();
        table.AddRow("a", "b");

        var laid = Layout().LayOut(table, contentWidth: 200);

        Assert.True(laid.HasRepeatHeader);
    }

    // --- Nested content ---

    [Fact]
    public void ALegacy_cell_text_lays_out_as_a_paragraph_in_the_cells_formatting()
    {
        var table = new WordTable();
        table.AddRow(row => row.AddCell(c => { c.Text = "ab"; c.Bold = true; c.FontSize = 20; }));

        var laid = Layout().LayOut(table, contentWidth: 200);
        var paragraph = laid.Rows[0].Cells[0].Content.OfType<ParagraphBlock>().Single();
        var fragment = paragraph.Lines[0].Fragments[0];

        Assert.Equal("ab", fragment.Text);
        Assert.True(fragment.Font.Bold);
        Assert.Equal(20, fragment.Font.SizePt);
    }

    [Fact]
    public void ANested_element_in_a_cell_is_laid_out()
    {
        var table = new WordTable();
        table.AddRow(row => row.AddCell(c =>
        {
            c.Elements.Add(new WordParagraph("nested"));
            c.Elements.Add(new WordImage(
                Convert.FromBase64String(OnePixelPng), "png", 10, 10));
        }));

        var laid = Layout().LayOut(table, contentWidth: 200);
        var content = laid.Rows[0].Cells[0].Content;

        Assert.Equal(2, content.Count);
        Assert.IsType<ParagraphBlock>(content[0]);
        var image = Assert.IsType<ImageBlock>(content[1]);
        Assert.Equal(10, image.WidthPt, precision: 6);
        Assert.Equal(10, image.HeightPt, precision: 6);
    }

    [Fact]
    public void ANested_table_is_laid_out_recursively()
    {
        var nested = new WordTable();
        nested.AddRow("inner");

        var table = new WordTable();
        table.AddRow(row => row.AddCell(c => c.Elements.Add(nested)));

        var laid = Layout().LayOut(table, contentWidth: 200);
        var block = Assert.IsType<TableBlock>(laid.Rows[0].Cells[0].Content[0]);

        Assert.Single(block.Table.Rows);
        // The nested table's height is the row's, so the outer row stands it plus margins.
        Assert.Equal(block.Table.Rows[0].Height, laid.Rows[0].Height, precision: 6);
    }

    [Fact]
    public void A_hyperlink_in_a_cell_is_drawn_in_the_word_link_colour()
    {
        var table = new WordTable();
        table.AddRow(row => row.AddCell(c => c.Elements.Add(new WordHyperlink("link", "https://example.com"))));

        var laid = Layout().LayOut(table, contentWidth: 200);
        var paragraph = laid.Rows[0].Cells[0].Content.OfType<ParagraphBlock>().Single();
        var decorations = paragraph.Lines[0].Fragments[0].Decorations;

        Assert.Equal("0563C1", decorations.Color?.Hex);
        Assert.True(decorations.Underline);
    }

    [Fact]
    public void A_vertical_alignment_offsets_the_content_within_the_row()
    {
        var table = new WordTable();
        table.AddRow(row =>
        {
            row.RowHeight = 40;
            row.AddCell(c =>
            {
                c.Text = "ab";
                c.VerticalAlignment = WordVerticalAlignment.Center;
            });
        });

        var laid = Layout().LayOut(table, contentWidth: 200);

        // 40 pt row, 11 pt of content (the Word-Normal default), zero vertical margins:
        // 29 pt of slack, half above.
        Assert.Equal(14.5, laid.Rows[0].Cells[0].ContentOffsetY, precision: 6);
    }

    private const string OnePixelPng =
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
}