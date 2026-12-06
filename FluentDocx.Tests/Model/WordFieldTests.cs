using FluentDocx.Model;

namespace FluentDocx.Tests.Model;

public class WordFieldTests
{
    [Fact]
    public void WordField_DefaultCtor_IsPage()
        => Assert.Equal(WordFieldKind.Page, new WordField().Kind);

    [Fact]
    public void WordField_Ctor_Kind_SetsKind()
        => Assert.Equal(WordFieldKind.Date, new WordField(WordFieldKind.Date).Kind);

    [Fact]
    public void WordField_Factories_SetExpectedKinds()
    {
        Assert.Equal(WordFieldKind.Page, WordField.Page().Kind);
        Assert.Equal(WordFieldKind.NumPages, WordField.NumPages().Kind);
        Assert.Equal(WordFieldKind.Date, WordField.Date().Kind);
        Assert.Equal(WordFieldKind.Time, WordField.Time().Kind);
        Assert.Equal(WordFieldKind.Author, WordField.Author().Kind);
        Assert.Equal(WordFieldKind.Template, WordField.Template().Kind);
    }

    [Fact]
    public void WordField_HyperlinkFactory_SetsDisplayResultToUrl()
    {
        var field = WordField.Hyperlink("https://example.com");
        Assert.Equal(WordFieldKind.Hyperlink, field.Kind);
        Assert.Equal("https://example.com", field.DisplayResult);
    }

    [Fact]
    public void WordField_SwitchesAndDisplayResult_AreSettable()
    {
        var field = new WordField(WordFieldKind.Ref)
        {
            Switches = "\\h",
            DisplayResult = "cached",
        };
        Assert.Equal("\\h", field.Switches);
        Assert.Equal("cached", field.DisplayResult);
    }

    [Fact]
    public void WordField_ApplyTo_ClonesIntoTarget()
    {
        var source = new WordField(WordFieldKind.Seq)
        {
            Switches = "\\a",
            DisplayResult = "3",
        };
        var target = WordDocument.Create();

        source.ApplyTo(target.Model);

        var clone = Assert.Single(target.Elements.OfType<WordField>());
        Assert.Equal(WordFieldKind.Seq, clone.Kind);
        Assert.Equal("\\a", clone.Switches);
        Assert.Equal("3", clone.DisplayResult);
        Assert.NotSame(source, clone);
    }
}