using FluentDocx.Rendering;

namespace FluentDocx.Tests.Rendering;

/// <summary>
/// The page box: what the document states wins, and what it does not state falls back
/// to A4 (oriented) with Word's one-inch margins — the defaults the plan records.
/// </summary>
public sealed class PageGeometryTests
{
    [Fact]
    public void Nothing_stated_resolves_to_A4_portrait_with_one_inch_margins()
    {
        var geometry = PageGeometry.Resolve(null, null, landscape: false, null, null, null, null);

        Assert.Equal(PageGeometry.A4WidthPt, geometry.WidthPt);
        Assert.Equal(PageGeometry.A4HeightPt, geometry.HeightPt);
        Assert.Equal(72, geometry.MarginTopPt);
        Assert.Equal(72, geometry.MarginBottomPt);
        Assert.Equal(72, geometry.MarginLeftPt);
        Assert.Equal(72, geometry.MarginRightPt);
    }

    [Fact]
    public void Landscape_swaps_the_A4_sides()
    {
        var geometry = PageGeometry.Resolve(null, null, landscape: true, null, null, null, null);

        Assert.Equal(PageGeometry.A4HeightPt, geometry.WidthPt);
        Assert.Equal(PageGeometry.A4WidthPt, geometry.HeightPt);
    }

    [Fact]
    public void A_stated_size_wins_over_the_orientation_default()
    {
        var geometry = PageGeometry.Resolve(400, 600, landscape: true, null, null, null, null);

        Assert.Equal(400, geometry.WidthPt);
        Assert.Equal(600, geometry.HeightPt);
    }

    [Fact]
    public void A_stated_width_alone_keeps_the_A4_height()
    {
        var geometry = PageGeometry.Resolve(500, null, landscape: false, null, null, null, null);

        Assert.Equal(500, geometry.WidthPt);
        Assert.Equal(PageGeometry.A4HeightPt, geometry.HeightPt);
    }

    [Fact]
    public void Stated_margins_are_honoured_side_by_side()
    {
        var geometry = PageGeometry.Resolve(null, null, landscape: false, 10, 20, 30, 40);

        Assert.Equal(10, geometry.MarginTopPt);
        Assert.Equal(20, geometry.MarginBottomPt);
        Assert.Equal(30, geometry.MarginLeftPt);
        Assert.Equal(40, geometry.MarginRightPt);
    }

    [Fact]
    public void The_content_box_is_the_page_less_the_margins()
    {
        var geometry = new PageGeometry(595.28, 841.89, 72, 72, 72, 72);

        Assert.Equal(595.28 - 144, geometry.ContentWidth, precision: 6);
        Assert.Equal(841.89 - 144, geometry.ContentHeight, precision: 6);
    }

    [Fact]
    public void The_chrome_distances_default_to_word_s_half_inch()
    {
        var geometry = PageGeometry.Resolve(null, null, false, null, null, null, null);

        Assert.Equal(36, geometry.HeaderDistancePt);
        Assert.Equal(36, geometry.FooterDistancePt);
    }

    [Fact]
    public void Stated_chrome_distances_are_honoured_side_by_side()
    {
        var geometry = PageGeometry.Resolve(null, null, false, null, null, null, null, 50, 60);

        Assert.Equal(50, geometry.HeaderDistancePt);
        Assert.Equal(60, geometry.FooterDistancePt);
    }
}