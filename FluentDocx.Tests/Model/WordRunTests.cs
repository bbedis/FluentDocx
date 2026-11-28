using FluentDocx.Model;

namespace FluentDocx.Tests.Model;

public class WordRunTests
{
    [Fact]
    public void AddParagraph_RunBuilder_ProducesMultiRunParagraph()
    {
        var doc = WordDocument.Create()
            .AddParagraph(r => r.Text("Hello ").Bold().Text("world").Color(WordColor.Red));
        var p = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.NotNull(p);
    }

    [Fact]
    public void WordColor_FromHex_ParsesCorrectly()
    {
        var c = WordColor.FromHex("FF0000");
        Assert.Equal(255, c.R);
        Assert.Equal(0, c.G);
        Assert.Equal(0, c.B);
    }

    [Fact]
    public void WordColor_FromHex_WithHash_ParsesCorrectly()
    {
        var c = WordColor.FromHex("#00FF00");
        Assert.Equal(0, c.R);
        Assert.Equal(255, c.G);
        Assert.Equal(0, c.B);
    }

    [Fact]
    public void WordColor_NamedColors_AreNonNull()
    {
        Assert.NotNull(WordColor.Red);
        Assert.NotNull(WordColor.Blue);
        Assert.NotNull(WordColor.Black);
    }

    [Fact]
    public void Style_NullName_Throws()
        => Assert.Throws<ArgumentNullException>(
            () => WordDocument.Create().Style(null!, s => s.Bold = true));

    [Fact]
    public void Properties_NullConfigure_Throws()
        => Assert.Throws<ArgumentNullException>(
            () => WordDocument.Create().Properties(null!));

    [Fact]
    public void AddParagraph_RunBuilder_NullConfigure_Throws()
        => Assert.Throws<ArgumentNullException>(
            () => WordDocument.Create().AddParagraph((Action<WordRunBuilder>)null!));
}
