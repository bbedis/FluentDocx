using FluentDocx.Model;

namespace FluentDocx.Tests.Model;

public class WordTableTests
{
    [Fact]
    public void AddRow_PreBuiltRow_AppendsRow()
    {
        var table = new WordTable();
        var row = new WordRow().AddCell("x").AddCell("y");

        table.AddRow(row);

        var added = Assert.Single(table.Rows);
        Assert.Same(row, added);
        Assert.Equal(2, added.Cells.Count);
    }

    [Fact]
    public void AddRow_NullRow_Throws()
        => Assert.Throws<ArgumentNullException>(() => new WordTable().AddRow((WordRow)null!));

    [Fact]
    public void WordCell_FontSize_IsSettable()
    {
        var cell = new WordCell("text") { FontSize = 11.5 };
        Assert.Equal(11.5, cell.FontSize);
    }

    #region Per-side borders (v7 phase D2.1)

    [Fact]
    public void Borders_AllSides_StoresEverySide()
    {
        var table = new WordTable().Borders(WordBorder.Single, WordColor.Red);

        Assert.Equal(6, table.BorderSides.Count);
        foreach (var side in new[]
        {
            WordBorderSide.Top, WordBorderSide.Left, WordBorderSide.Bottom,
            WordBorderSide.Right, WordBorderSide.InsideHorizontal, WordBorderSide.InsideVertical,
        })
        {
            Assert.Equal(WordBorder.Single, table.BorderSides[side].Style);
            Assert.Same(WordColor.Red, table.BorderSides[side].Color);
        }
    }

    [Fact]
    public void Borders_NamedSidesOnly_StoresThoseSidesAlone()
    {
        var table = new WordTable().Borders(WordBorderSide.Bottom, WordBorder.Single);

        var border = Assert.Single(table.BorderSides);
        Assert.Equal(WordBorderSide.Bottom, border.Key);
        Assert.Equal(WordBorder.Single, border.Value.Style);
        Assert.Null(border.Value.Color);
    }

    [Fact]
    public void Borders_NamingMoreSides_LeavesTheRestAsTheyWere()
    {
        var table = new WordTable()
            .Borders(WordBorderSide.Top, WordBorder.Double)
            .Borders(WordBorderSide.Bottom, WordBorder.Dotted);

        Assert.Equal(2, table.BorderSides.Count);
        Assert.Equal(WordBorder.Double, table.BorderSides[WordBorderSide.Top].Style);
        Assert.Equal(WordBorder.Dotted, table.BorderSides[WordBorderSide.Bottom].Style);
    }

    [Fact]
    public void Borders_NamingASideTwice_OverwritesThatSide()
    {
        var table = new WordTable()
            .Borders(WordBorderSide.Top, WordBorder.Single)
            .Borders(WordBorderSide.Top, WordBorder.Thick, WordColor.Blue);

        var border = Assert.Single(table.BorderSides);
        Assert.Equal(WordBorderSide.Top, border.Key);
        Assert.Equal(WordBorder.Thick, border.Value.Style);
        Assert.Same(WordColor.Blue, border.Value.Color);
    }

    [Fact]
    public void Borders_NoneStyle_OnANamedSide_DrawsNoLine()
    {
        var table = new WordTable()
            .Borders(WordBorderSide.Bottom, WordBorder.Single)
            .Borders(WordBorderSide.Bottom, WordBorder.None);

        Assert.Equal(WordBorder.None, table.BorderSides[WordBorderSide.Bottom].Style);
    }

    [Fact]
    public void Borders_NoSideNamed_Throws()
        => Assert.Throws<ArgumentOutOfRangeException>(
            () => new WordTable().Borders(WordBorderSide.None, WordBorder.Single));

    [Fact]
    public void Borders_AllSideAndTheAllSidesCall_StoreTheSameThing()
    {
        var viaCall = new WordTable().Borders(WordBorder.Double);
        var viaSide = new WordTable().Borders(WordBorderSide.All, WordBorder.Double);

        Assert.Equal(viaSide.BorderSides.Count, viaCall.BorderSides.Count);
        foreach (var side in viaSide.BorderSides.Keys)
            Assert.Equal(viaSide.BorderSides[side], viaCall.BorderSides[side]);
    }

    [Fact]
    public void WordBorderSide_All_IsTheCombinationOfEverySide()
        => Assert.Equal(
            WordBorderSide.Top | WordBorderSide.Left | WordBorderSide.Bottom |
            WordBorderSide.Right | WordBorderSide.InsideHorizontal | WordBorderSide.InsideVertical,
            WordBorderSide.All);

    #endregion
}