using FluentDocx.Model;

namespace FluentDocx.Template;

/// <summary>
/// Covers <see cref="TokenReplacer"/> — the token substitution the template layer owns.
/// Reached today only through <see cref="WordDocument.Replace"/>, which is why these tests
/// name the collaborator rather than the facade.
/// </summary>
public class TokenReplacerTests
{
    [Fact]
    public void Replace_SubstitutesAParagraphToken()
    {
        var doc = WordDocument.Create().AddParagraph("Hello, {{Name}}!");

        TokenReplacer.Replace(doc, "Name", "World");

        Assert.Equal("Hello, World!", doc.Elements.OfType<WordParagraph>().Single().Text);
    }

    [Fact]
    public void Replace_NullValue_RemovesTheToken()
    {
        var doc = WordDocument.Create().AddParagraph("a{{X}}b");

        TokenReplacer.Replace(doc, "X", null);

        Assert.Equal("ab", doc.Elements.OfType<WordParagraph>().Single().Text);
    }

    [Fact]
    public void Replace_SkipsElementsThatAreNotTextCarriers()
    {
        // A table among the elements must not break the walk, and must not be substituted.
        var doc = WordDocument.Create()
            .AddParagraph("{{Name}}")
            .AddTable(t => t.AddRow("{{Name}}"))
            .AddBullet("{{Name}}");

        TokenReplacer.Replace(doc, "Name", "value");

        Assert.Equal("value", doc.Elements.OfType<WordParagraph>().Single().Text);
        Assert.Equal("{{Name}}", doc.Elements.OfType<WordTable>().Single().Rows[0].Cells[0].Text);
    }

    [Fact]
    public void Replace_SubstitutesABulletAndANumberedItemToken()
    {
        var doc = WordDocument.Create()
            .AddBullet("Hello, {{Name}}!")
            .AddNumber("Item {{N}}");

        TokenReplacer.Replace(doc, "Name", "World");
        TokenReplacer.Replace(doc, "N", "1");

        Assert.Equal("Hello, World!", doc.Elements.OfType<WordListItem>().First(i => !i.IsNumbered).FullText);
        Assert.Equal("Item 1", doc.Elements.OfType<WordListItem>().First(i => i.IsNumbered).FullText);
    }

    [Fact]
    public void Replace_NullValue_RemovesTheBulletToken()
    {
        var doc = WordDocument.Create().AddBullet("a{{X}}b");

        TokenReplacer.Replace(doc, "X", null);

        Assert.Equal("ab", doc.Elements.OfType<WordListItem>().Single().FullText);
    }

    [Fact]
    public void Replace_LeavesParagraphsWithoutTheToken_Alone()
    {
        var doc = WordDocument.Create().AddParagraph("untouched");

        TokenReplacer.Replace(doc, "Name", "value");

        Assert.Equal("untouched", doc.Elements.OfType<WordParagraph>().Single().Text);
    }

    [Fact]
    public void Replace_NullModel_Throws()
    {
        Assert.Throws<ArgumentNullException>(
            () => TokenReplacer.Replace(null!, "Name", "value"));
    }

    [Fact]
    public void Replace_NullKey_Throws()
    {
        var doc = WordDocument.Create().AddParagraph("{{Name}}");

        Assert.Throws<ArgumentNullException>(
            () => TokenReplacer.Replace(doc, null!, "value"));
    }
}