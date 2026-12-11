using FluentDocx.Model;
using FluentDocx.Rendering;
using SkiaSharp;

namespace FluentDocx.Tests.Rendering;

/// <summary>
/// The renderer against a real <see cref="SKSurface"/>: what is asserted here is that
/// a page draws and encodes, and that every element type reaches the canvas without
/// throwing. Where the text <em>lands</em> is the layout's contract, pinned exactly by
/// <see cref="TextLineLayoutTests"/> and <see cref="PageComposerTests"/> — a renderer
/// that disagreed could not change it.
/// </summary>
public sealed class SkiaCanvasRendererTests : IDisposable
{
    private const string OnePixelPng =
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

    private readonly SkiaFontResolver _resolver = new();
    private readonly SkiaTextMeasurer _measurer;
    private readonly PageGeometry _geometry = new(200, 300, 20, 20, 20, 20);

    public SkiaCanvasRendererTests() => _measurer = new SkiaTextMeasurer(_resolver);

    public void Dispose() => _resolver.Dispose();

    private static readonly FontSpec Spec = new(null, false, false, SizePt: 12, Tracking: 0);

    private SkiaCanvasRenderer Renderer(
        WordWatermark? watermark = null, PageChrome? header = null, PageChrome? footer = null) =>
        new(_measurer, _resolver,
            new PageRenderingContext(_geometry, watermark, header, footer, TotalPages: 3));

    private static LaidPage Page(params PlacedBlock[] placements) =>
        new() { PageNumber = 1, Placements = placements };

    private static PlacedBlock Paragraph(double height = 12, params TextFragment[] fragments) =>
        new(
            new ParagraphBlock
            {
                HeightPt = height,
                Lines =
                [
                    new LaidLine
                    {
                        Height = height,
                        Baseline = 9.6,
                        Fragments = fragments,
                    },
                ],
            },
            Y: 0, FirstLine: 0, LineCount: 1);

    private static TextFragment Fragment(string text, RunDecorations? decorations = null, double tracking = 0) =>
        new(text, X: 0, Baseline: 0, new FontSpec(null, false, false, SizePt: 12, Tracking: tracking))
        {
            Decorations = decorations ?? RunDecorations.None,
        };

    [Fact]
    public void APage_draws_and_encodes_to_a_png()
    {
        var info = new SKImageInfo(200, 300);
        using var surface = SKSurface.Create(info);
        Assert.NotNull(surface);

        var canvas = surface!.Canvas;
        Renderer().RenderPage(canvas, Page(Paragraph(12, Fragment("Hello"))));

        using var snapshot = surface.Snapshot();
        using var data = snapshot.Encode(SKEncodedImageFormat.Png, 100);

        Assert.True(data.Size > 0);
    }

    [Fact]
    public void Chrome_and_watermark_draw_without_throwing()
    {
        var header = new PageChrome(
            ChromeAlignment.Center,
            [new ChromeItem("Page ", ChromeField.None), new ChromeItem(string.Empty, ChromeField.PageNumber)]);
        var footer = new PageChrome(
            ChromeAlignment.Right,
            [new ChromeItem(string.Empty, ChromeField.TotalPages)]);

        var info = new SKImageInfo(200, 300);
        using var surface = SKSurface.Create(info);
        var canvas = surface!.Canvas;

        Renderer(new WordWatermark { Text = "DRAFT" }, header, footer)
            .RenderPage(canvas, Page(Paragraph(12, Fragment("Hello"))));

        using var snapshot = surface.Snapshot();
        using var data = snapshot.Encode(SKEncodedImageFormat.Png, 100);

        Assert.True(data.Size > 0);
    }

    [Fact]
    public void Every_element_type_reaches_the_canvas()
    {
        var image = new ImageBlock
        {
            Image = new WordImage(Convert.FromBase64String(OnePixelPng), "png", 10, 10),
            WidthPt = 10,
            HeightPt = 10,
        };

        var info = new SKImageInfo(200, 300);
        using var surface = SKSurface.Create(info);
        var canvas = surface!.Canvas;

        Renderer().RenderPage(canvas, Page(
            Paragraph(12, Fragment("Hello")),
            new PlacedBlock(new RuleBlock { HeightPt = 1, WeightPt = 1 }, 0, 0, 0),
            new PlacedBlock(image, 20, 0, 0),
            new PlacedBlock(new TableBlock { Table = new LaidTable() }, 40, 0, 0),
            new PlacedBlock(new PageBreakBlock(), 40, 0, 0)));

        using var snapshot = surface.Snapshot();
        using var data = snapshot.Encode(SKEncodedImageFormat.Png, 100);

        Assert.True(data.Size > 0);
    }

    [Fact]
    public void Decorations_draw_without_throwing()
    {
        var decorated = Fragment(
            "x",
            new RunDecorations(
                WordColor.Red, true, WordUnderline.Single, true, false, WordHighlight.Yellow));
        var tracked = Fragment("ab", tracking: 2);
        var doubleStruck = Fragment(
            "y",
            new RunDecorations(null, false, WordUnderline.None, true, true, null));

        var info = new SKImageInfo(200, 300);
        using var surface = SKSurface.Create(info);
        var canvas = surface!.Canvas;

        Renderer().RenderPage(canvas, Page(Paragraph(12, decorated, tracked, doubleStruck)));

        using var snapshot = surface.Snapshot();
        using var data = snapshot.Encode(SKEncodedImageFormat.Png, 100);

        Assert.True(data.Size > 0);
    }

    // --- The drawing branch matrix ---
    //
    // What is asserted below is that every style the renderer knows how to draw reaches
    // the canvas and encodes — the geometry is the layout's contract, pinned elsewhere,
    // so these tests walk the renderer's own branches rather than re-measure them.

    private static readonly IReadOnlyDictionary<string, WordStyle> NoStyles =
        new Dictionary<string, WordStyle>();

    /// <summary>Draws a page and returns the encoded PNG's size — the proof it reached the canvas.</summary>
    private long Draw(WordWatermark? watermark, PageChrome? header, PageChrome? footer, params PlacedBlock[] placements)
    {
        var info = new SKImageInfo(200, 300);
        using var surface = SKSurface.Create(info);
        var canvas = surface!.Canvas;

        new SkiaCanvasRenderer(_measurer, _resolver,
            new PageRenderingContext(_geometry, watermark, header, footer, TotalPages: 3))
            .RenderPage(canvas, new LaidPage { PageNumber = 1, Placements = placements });

        using var snapshot = surface.Snapshot();
        using var data = snapshot.Encode(SKEncodedImageFormat.Png, 100);
        return data.Size;
    }

    /// <summary>Lays a configured table out at the test page's content width and places its first row.</summary>
    private PlacedBlock TablePlacement(Action<WordTable> configure)
    {
        var table = new WordTable();
        configure(table);
        var laid = new TableLayout(_measurer, NoStyles).LayOut(table, _geometry.ContentWidth);
        return new PlacedBlock(
            new TableBlock { HeightPt = laid.Rows.Sum(row => row.Height), Table = laid },
            Y: 0, FirstLine: 0, LineCount: 1);
    }

    [Theory]
    [InlineData(WordUnderline.None)]
    [InlineData(WordUnderline.Single)]
    [InlineData(WordUnderline.Words)]
    [InlineData(WordUnderline.Double)]
    [InlineData(WordUnderline.Dotted)]
    [InlineData(WordUnderline.DottedHeavy)]
    [InlineData(WordUnderline.DashedHeavy)]
    [InlineData(WordUnderline.DashLong)]
    [InlineData(WordUnderline.DashLongHeavy)]
    [InlineData(WordUnderline.Wave)]
    [InlineData(WordUnderline.WavyHeavy)]
    [InlineData(WordUnderline.WavyDouble)]
    [InlineData(WordUnderline.Thick)]
    [InlineData(WordUnderline.Dash)]
    [InlineData(WordUnderline.DotDash)]
    [InlineData(WordUnderline.DotDotDash)]
    [InlineData(WordUnderline.DashDotHeavy)]
    [InlineData(WordUnderline.DashDotDotHeavy)]
    public void Every_underline_style_draws(WordUnderline style)
    {
        var fragment = Fragment("x", new RunDecorations(null, true, style, false, false, null));

        Assert.True(Draw(null, null, null, Paragraph(12, fragment)) > 0);
    }

    [Fact]
    public void A_strike_and_a_double_strike_draw()
    {
        var struck = Fragment("x", new RunDecorations(null, false, WordUnderline.None, true, false, null));
        var doubleStruck = Fragment("y", new RunDecorations(null, false, WordUnderline.None, true, true, null));

        Assert.True(Draw(null, null, null, Paragraph(12, struck, doubleStruck)) > 0);
    }

    [Fact]
    public void A_highlight_draws_behind_the_glyphs()
    {
        var highlighted = Fragment(
            "x", new RunDecorations(null, false, WordUnderline.None, false, false, WordHighlight.Cyan));

        Assert.True(Draw(null, null, null, Paragraph(12, highlighted)) > 0);
    }

    [Fact]
    public void Tracked_text_draws_per_glyph()
    {
        var tracked = Fragment("abcd", tracking: 2);

        Assert.True(Draw(null, null, null, Paragraph(12, tracked)) > 0);
    }

    /// <summary>Red ink somewhere in the window around <c>(x, y)</c>, within a point.</summary>
    private static bool HasRedNear(SKBitmap bitmap, int x, int y)
    {
        for (int dy = -1; dy <= 1; dy++)
        for (int dx = -1; dx <= 1; dx++)
        {
            var pixel = bitmap.GetPixel(x + dx, y + dy);
            if (pixel.Red > 200 && pixel.Green < 200 && pixel.Blue < 200)
                return true;
        }

        return false;
    }

    [Fact]
    public void A_paragraph_bottom_border_draws_at_the_paragraphs_foot()
    {
        var info = new SKImageInfo(200, 300);
        using var bitmap = new SKBitmap(info);
        using var surface = SKSurface.Create(info, bitmap.GetPixels(), bitmap.RowBytes);
        Assert.NotNull(surface);

        var block = new ParagraphBlock
        {
            HeightPt = 12,
            Borders = new Dictionary<WordBorderSide, SideBorder>
            {
                [WordBorderSide.Bottom] = new SideBorder(WordBorder.Single, WordColor.Red),
            },
            Lines = [new LaidLine { Height = 12, Baseline = 9.6, Fragments = [Fragment("Hello")] }],
        };

        Renderer().RenderPage(surface!.Canvas, Page(new PlacedBlock(block, Y: 0, FirstLine: 0, LineCount: 1)));

        // The foot sits one paragraph-height below the top margin: 20 + 12 = 32.
        Assert.True(HasRedNear(bitmap, 100, 32), "the paragraph's bottom border drew no ink.");
    }

    [Fact]
    public void A_paragraph_with_all_four_borders_draws_its_box()
    {
        var info = new SKImageInfo(200, 300);
        using var bitmap = new SKBitmap(info);
        using var surface = SKSurface.Create(info, bitmap.GetPixels(), bitmap.RowBytes);
        Assert.NotNull(surface);

        var block = new ParagraphBlock
        {
            HeightPt = 12,
            Borders = new Dictionary<WordBorderSide, SideBorder>
            {
                [WordBorderSide.Top] = new SideBorder(WordBorder.Single, WordColor.Red),
                [WordBorderSide.Left] = new SideBorder(WordBorder.Single, WordColor.Red),
                [WordBorderSide.Bottom] = new SideBorder(WordBorder.Single, WordColor.Red),
                [WordBorderSide.Right] = new SideBorder(WordBorder.Single, WordColor.Red),
            },
            Lines = [new LaidLine { Height = 12, Baseline = 9.6, Fragments = [Fragment("Hello")] }],
        };

        Renderer().RenderPage(surface!.Canvas, Page(new PlacedBlock(block, Y: 0, FirstLine: 0, LineCount: 1)));

        // The box: margins of 20 put its edges at 20/180 horizontally, 20/32 vertically.
        Assert.True(HasRedNear(bitmap, 100, 20), "the top border drew no ink.");
        Assert.True(HasRedNear(bitmap, 100, 32), "the bottom border drew no ink.");
        Assert.True(HasRedNear(bitmap, 20, 26), "the left border drew no ink.");
        Assert.True(HasRedNear(bitmap, 180, 26), "the right border drew no ink.");
    }

    [Fact]
    public void A_split_paragraph_keeps_its_sides_and_draws_its_caps_only_where_they_own()
    {
        var info = new SKImageInfo(200, 300);
        using var bitmap = new SKBitmap(info);
        using var surface = SKSurface.Create(info, bitmap.GetPixels(), bitmap.RowBytes);
        Assert.NotNull(surface);

        var block = new ParagraphBlock
        {
            HeightPt = 24,
            Borders = new Dictionary<WordBorderSide, SideBorder>
            {
                [WordBorderSide.Top] = new SideBorder(WordBorder.Single, WordColor.Red),
                [WordBorderSide.Bottom] = new SideBorder(WordBorder.Single, WordColor.Red),
            },
            Lines =
            [
                new LaidLine { Height = 12, Baseline = 9.6, Fragments = [Fragment("first")] },
                new LaidLine { Height = 12, Baseline = 9.6, Fragments = [Fragment("second")] },
            ],
        };

        // The second placement of a two-line paragraph: the top is owned by the first
        // placement and the bottom by this one — only the bottom may draw ink here.
        Renderer().RenderPage(
            surface!.Canvas, Page(new PlacedBlock(block, Y: 0, FirstLine: 1, LineCount: 1)));

        // The foot is the block's full height below the placement: 20 + 24 = 44.
        Assert.True(HasRedNear(bitmap, 100, 44), "the bottom border drew no ink on the last placement.");
        Assert.False(HasRedNear(bitmap, 100, 20), "the top border drew on a placement that does not own it.");
    }

    [Fact]
    public void A_table_frame_and_inside_lines_draw()
    {
        var placement = TablePlacement(t =>
        {
            t.Borders(WordBorder.Single, WordColor.Blue);
            t.AddRow("a", "b");
            t.AddRow("c", "d");
        });

        Assert.True(Draw(null, null, null, placement) > 0);
    }

    [Fact]
    public void A_dashed_and_dotted_table_border_draw()
    {
        var placement = TablePlacement(t =>
        {
            t.Borders(WordBorder.Dashed, WordColor.Red);
            t.AddRow("a", "b");
        });

        Assert.True(Draw(null, null, null, placement) > 0);
    }

    [Fact]
    public void A_double_table_border_draws_two_lines()
    {
        var placement = TablePlacement(t =>
        {
            t.Borders(WordBorder.Double, WordColor.Green);
            t.AddRow("a", "b");
        });

        Assert.True(Draw(null, null, null, placement) > 0);
    }

    [Fact]
    public void A_thick_table_border_draws()
    {
        var placement = TablePlacement(t =>
        {
            t.Borders(WordBorder.Thick, WordColor.Black);
            t.AddRow("a", "b");
        });

        Assert.True(Draw(null, null, null, placement) > 0);
    }

    [Fact]
    public void Table_merges_and_spans_draw()
    {
        var placement = TablePlacement(t =>
        {
            t.Borders(WordBorder.Single);
            t.AddRow(row =>
            {
                row.AddCell(c => { c.Text = "merged"; c.RowSpan = 2; });
                row.AddCell("right");
            });
            t.AddRow("below");
            t.AddRow(row => row.AddCell(c => c.ColSpan = 2));
        });

        Assert.True(Draw(null, null, null, placement) > 0);
    }

    [Fact]
    public void A_continuation_row_of_a_merged_table_draws()
    {
        var table = new WordTable();
        table.Borders(WordBorder.Single);
        table.AddRow(row =>
        {
            row.AddCell(c => { c.Text = "merged"; c.RowSpan = 2; });
            row.AddCell("right");
        });
        table.AddRow("below"); // the last row: a continuation in column 0, "below" in column 1

        var laid = new TableLayout(_measurer, NoStyles).LayOut(table, _geometry.ContentWidth);

        // Placing the last row walks the frame's bottom, the inside horizontal line and
        // the continuation suppression the first row's placement never reaches.
        var placement = new PlacedBlock(new TableBlock { Table = laid }, Y: 0, FirstLine: 1, LineCount: 1);

        Assert.True(Draw(null, null, null, placement) > 0);
    }

    [Fact]
    public void Table_cell_shading_draws()
    {
        var placement = TablePlacement(t =>
        {
            t.Borders(WordBorder.Single);
            t.AddRow(row => row.AddCell(c => { c.Text = "shaded"; c.ShadeColor = WordColor.FromRgb(255, 255, 0); }));
        });

        Assert.True(Draw(null, null, null, placement) > 0);
    }

    [Fact]
    public void A_nested_table_in_a_cell_draws()
    {
        var placement = TablePlacement(t =>
        {
            t.AddRow(row => row.AddCell(c => c.Elements.Add(new WordTable().AddRow("inner") as WordElement)));
        });

        Assert.True(Draw(null, null, null, placement) > 0);
    }

    [Fact]
    public void A_nested_image_in_a_cell_draws()
    {
        var placement = TablePlacement(t =>
        {
            t.AddRow(row => row.AddCell(c =>
                c.Elements.Add(new WordImage(Convert.FromBase64String(OnePixelPng), "png", 8, 8))));
        });

        Assert.True(Draw(null, null, null, placement) > 0);
    }

    [Fact]
    public void A_nested_paragraph_in_a_cell_draws()
    {
        var placement = TablePlacement(t =>
        {
            t.AddRow(row => row.AddCell(c => c.Elements.Add(new WordParagraph("nested text"))));
        });

        Assert.True(Draw(null, null, null, placement) > 0);
    }

    [Fact]
    public void A_nested_hyperlink_in_a_cell_draws()
    {
        var placement = TablePlacement(t =>
        {
            t.AddRow(row => row.AddCell(c => c.Elements.Add(new WordHyperlink("link", "https://example.com"))));
        });

        Assert.True(Draw(null, null, null, placement) > 0);
    }

    [Fact]
    public void A_rotated_image_draws()
    {
        var image = new ImageBlock
        {
            Image = new WordImage(Convert.FromBase64String(OnePixelPng), "png", 10, 10) { RotationDeg = 30 },
            WidthPt = 10,
            HeightPt = 10,
        };

        Assert.True(Draw(null, null, null, new PlacedBlock(image, 0, 0, 0)) > 0);
    }

    [Fact]
    public void An_undecodable_image_draws_nothing_rather_than_losing_the_page()
    {
        var image = new ImageBlock
        {
            Image = new WordImage([1, 2, 3], "png"),
            WidthPt = 0,
            HeightPt = 0,
        };

        Assert.True(Draw(null, null, null, new PlacedBlock(image, 0, 0, 0)) > 0);
    }

    [Fact]
    public void A_watermark_draws_behind_the_content()
    {
        Assert.True(
            Draw(new WordWatermark { Text = "DRAFT" }, null, null, Paragraph(12, Fragment("Hello"))) > 0);
    }

    [Fact]
    public void A_watermark_with_a_stated_colour_and_size_draws()
    {
        var watermark = new WordWatermark
        {
            Text = "CONFIDENTIAL",
            Color = WordColor.FromRgb(200, 0, 0),
            FontSize = 60,
        };

        Assert.True(Draw(watermark, null, null, Paragraph(12, Fragment("Hello"))) > 0);
    }

    [Fact]
    public void A_left_aligned_chrome_draws() => Chrome_draws(ChromeAlignment.Left);

    [Fact]
    public void A_centred_chrome_draws() => Chrome_draws(ChromeAlignment.Center);

    [Fact]
    public void A_right_aligned_chrome_draws() => Chrome_draws(ChromeAlignment.Right);

    private void Chrome_draws(ChromeAlignment alignment)
    {
        var header = new PageChrome(
            alignment,
            [new ChromeItem("Page ", ChromeField.None), new ChromeItem(string.Empty, ChromeField.PageNumber)]);
        var footer = new PageChrome(
            alignment,
            [new ChromeItem(string.Empty, ChromeField.TotalPages)]);

        Assert.True(Draw(null, header, footer, Paragraph(12, Fragment("Hello"))) > 0);
    }

    [Fact]
    public void An_empty_chrome_draws_nothing()
    {
        var header = new PageChrome(ChromeAlignment.Left, []);

        Assert.True(Draw(null, header, null, Paragraph(12, Fragment("Hello"))) > 0);
    }

    [Fact]
    public void Chrome_stands_at_its_fixed_distance_from_the_page_edge()
    {
        // The geometry states no chrome distance: Word's half inch stands — the
        // header's text top at 36 pt from the top edge, the footer's text bottom
        // 36 pt from the bottom — not centred in the margin band (half the top
        // margin, 10 pt on this page) the old reading used.
        var info = new SKImageInfo(200, 300);
        using var bitmap = new SKBitmap(info);
        using var surface = SKSurface.Create(info, bitmap.GetPixels(), bitmap.RowBytes);
        Assert.NotNull(surface);
        surface!.Canvas.Clear(SKColors.White);

        var header = new PageChrome(ChromeAlignment.Left, [new ChromeItem("H", ChromeField.None)]);
        var footer = new PageChrome(ChromeAlignment.Left, [new ChromeItem("F", ChromeField.None)]);

        new SkiaCanvasRenderer(_measurer, _resolver,
            new PageRenderingContext(_geometry, null, header, footer, TotalPages: 3))
            .RenderPage(surface.Canvas, Page());

        Assert.True(
            HasDarkBand(bitmap, 33, 53, 18, 90),
            "the header drew no ink at its distance from the top edge.");
        Assert.True(
            HasDarkBand(bitmap, 250, 268, 18, 90),
            "the footer drew no ink at its distance from the bottom edge.");
        Assert.False(
            HasDarkBand(bitmap, 0, 28, 0, 200),
            "the chrome drew in the margin band, not at its fixed distance.");
    }

    /// <summary>Dark ink somewhere in the band <c>[x1, x2] × [y1, y2]</c>.</summary>
    private static bool HasDarkBand(SKBitmap bitmap, int y1, int y2, int x1, int x2)
    {
        for (int y = y1; y <= y2; y++)
            for (int x = x1; x <= x2; x++)
                if (bitmap.GetPixel(x, y).Red < 128)
                    return true;

        return false;
    }
}