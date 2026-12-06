using FluentDocx.Model;

namespace FluentDocx.Tests.Model;

public class WordBookmarkTests
{
    [Fact]
    public void WordBookmark_Ctor_Name_SetsName()
    {
        var bookmark = new WordBookmark("Section1");
        Assert.Equal("Section1", bookmark.Name);
        Assert.Equal(string.Empty, bookmark.Text);
    }

    [Fact]
    public void WordBookmark_Ctor_NullName_Throws()
        => Assert.Throws<ArgumentNullException>(() => new WordBookmark(null!));

    [Fact]
    public void WordBookmark_Ctor_NameAndText_SetsBoth()
    {
        var bookmark = new WordBookmark("Anchor", "bookmarked content");
        Assert.Equal("Anchor", bookmark.Name);
        Assert.Equal("bookmarked content", bookmark.Text);
    }

    [Fact]
    public void WordBookmark_Ctor_NullText_DefaultsToEmpty()
        => Assert.Equal(string.Empty, new WordBookmark("Anchor", null!).Text);

    [Fact]
    public void WordBookmark_Text_IsSettable()
    {
        var bookmark = new WordBookmark("Anchor") { Text = "set later" };
        Assert.Equal("set later", bookmark.Text);
    }

    [Fact]
    public void WordBookmark_ApplyTo_ClonesIntoTarget()
    {
        var source = new WordBookmark("Clone", "payload");
        var target = WordDocument.Create();

        source.ApplyTo(target.Model);

        var clone = Assert.Single(target.Elements.OfType<WordBookmark>());
        Assert.Equal("Clone", clone.Name);
        Assert.Equal("payload", clone.Text);
        Assert.NotSame(source, clone);
    }
}