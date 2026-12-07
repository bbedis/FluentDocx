using FluentDocx.Model;

namespace FluentDocx.Tests.Model;

/// <summary>
/// The horizontal rule — a line that divides a document, added in v7 phase D2.1.
/// </summary>
/// <remarks>
/// The rule exists so a caller does not have to fake a divider with a bordered table.
/// What is tested here is the element itself: what it carries, what it refuses, and
/// that a clone keeps both — a merge or a batch render goes through <c>ApplyTo</c>.
/// </remarks>
public class WordRuleTests
{
    [Fact]
    public void WordRule_DefaultWeight_IsAHairline()
        => Assert.Equal(0.75, new WordRule().Weight);

    [Fact]
    public void WordRule_DefaultWeight_IsThePublicDefault()
        => Assert.Equal(WordRule.DefaultWeightPt, new WordRule().Weight);

    [Fact]
    public void WordRule_Weight_IsSettable()
    {
        var rule = new WordRule { Weight = 2 };

        Assert.Equal(2, rule.Weight);
    }

    [Fact]
    public void WordRule_NegativeWeight_Throws()
        => Assert.Throws<ArgumentOutOfRangeException>(() => new WordRule { Weight = -0.5 });

    [Fact]
    public void WordRule_Color_DefaultsToNull()
        => Assert.Null(new WordRule().Color);

    [Fact]
    public void WordRule_Color_IsSettable()
    {
        var rule = new WordRule { Color = WordColor.Gray };

        Assert.Same(WordColor.Gray, rule.Color);
    }

    [Fact]
    public void WordRule_ApplyTo_CopiesWeightAndColour()
    {
        var source = new WordRule { Weight = 3, Color = WordColor.Red };
        var target = new DocumentModel();

        source.ApplyTo(target);

        var clone = Assert.IsType<WordRule>(Assert.Single(target.Elements));
        Assert.Equal(3, clone.Weight);
        Assert.Same(WordColor.Red, clone.Color);
    }

    [Fact]
    public void AddRule_WithNoArguments_AddsARuleAtTheDefaultWeight()
    {
        var doc = WordDocument.Create().AddRule();

        var rule = Assert.IsType<WordRule>(Assert.Single(doc.Elements));
        Assert.Equal(WordRule.DefaultWeightPt, rule.Weight);
        Assert.Null(rule.Color);
    }

    [Fact]
    public void AddRule_WithWeightAndColor_AppliesBoth()
    {
        var doc = WordDocument.Create().AddRule(2, WordColor.Blue);

        var rule = Assert.IsType<WordRule>(Assert.Single(doc.Elements));
        Assert.Equal(2, rule.Weight);
        Assert.Same(WordColor.Blue, rule.Color);
    }

    [Fact]
    public void AddRule_WithConfigure_AppliesWhatTheLambdaSet()
    {
        var doc = WordDocument.Create().AddRule(r =>
        {
            r.Weight = 4;
            r.Color = WordColor.GrayDark;
        });

        var rule = Assert.IsType<WordRule>(Assert.Single(doc.Elements));
        Assert.Equal(4, rule.Weight);
        Assert.Same(WordColor.GrayDark, rule.Color);
    }

    [Fact]
    public void AddRule_NullConfigure_Throws()
        => Assert.Throws<ArgumentNullException>(
            () => WordDocument.Create().AddRule((Action<WordRule>)null!));

    [Fact]
    public void AddRule_ReturnsTheSameDocument()
    {
        var doc = WordDocument.Create();

        Assert.Same(doc, doc.AddRule());
        Assert.Same(doc, doc.AddRule(r => { }));
    }
}