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
}