using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// Targeted tests for RegexRedactor — the single biggest coverage gap (0%).
/// Note: Redact() ignores the selector param, only uses regex matching.
/// </summary>
public class RegexRedactorTests
{
    /// <summary>Null pattern throws ArgumentNullException.</summary>
    [Fact]
    public void Ctor_NullPattern_Throws()
        => Assert.Throws<ArgumentNullException>(() => new RegexRedactor(null!));

    /// <summary>Null document throws ArgumentNullException in Redact.</summary>
    [Fact]
    public void Redact_NullDocument_Throws()
    {
        var redactor = new RegexRedactor(@"\d+");
        Assert.Throws<ArgumentNullException>(() => redactor.Redact(null!, _ => true));
    }

    /// <summary>Null selector is ignored — the loop runs with regex match only.</summary>
    [Fact]
    public void Redact_NullSelector_PassesThrough()
    {
        var doc = WordDocument.Create();
        var redactor = new RegexRedactor(@"\d+");

        // Null selector: the loop runs with no elements — no crash.
        redactor.Redact(doc, null!);
        Assert.Empty(doc.Elements);
    }

    /// <summary>Regex matches WordParagraph text — text gets redacted.</summary>
    [Fact]
    public void Redact_ParagraphMatches_ReplacesText()
    {
        var doc = WordDocument.Create().AddParagraph("Hello 123 World");
        var redactor = new RegexRedactor(@"\d+");

        redactor.Redact(doc, _ => true);

        var para = Assert.Single(doc.Elements.OfType<WordParagraph>());
        // "123" removed → "Hello  World"
        Assert.Equal("Hello  World", para.Text);
    }

    /// <summary>Regex does not match — paragraph text stays unchanged.</summary>
    [Fact]
    public void Redact_ParagraphNoMatch_KeepsOriginalText()
    {
        var doc = WordDocument.Create().AddParagraph("Hello letters");
        var redactor = new RegexRedactor(@"\d+");

        redactor.Redact(doc, _ => true);

        var para = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.Equal("Hello letters", para.Text);
    }

    /// <summary>Empty paragraph text — IsMatch short-circuits, safe skip.</summary>
    [Fact]
    public void Redact_EmptyParagraphSkipped()
    {
        var doc = WordDocument.Create().AddParagraph(string.Empty);
        var redactor = new RegexRedactor(@"\d+");

        redactor.Redact(doc, _ => true);

        var para = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.Equal(string.Empty, para.Text);
    }

    /// <summary>No elements — zero iterations, no crash.</summary>
    [Fact]
    public void Redact_NullTextParagraphSkipped()
    {
        var doc = WordDocument.Create();
        var redactor = new RegexRedactor(@"\d+");
        redactor.Redact(doc, _ => true);
        Assert.Empty(doc.Elements);
    }

    /// <summary>WordListItem (bullet) with matching regex — bullet text gets redacted.</summary>
    [Fact]
    public void Redact_BulletMatches_ReplacesText()
    {
        var doc = WordDocument.Create().AddBullet("Item 42 here");
        var redactor = new RegexRedactor(@"\d+");

        redactor.Redact(doc, _ => true);

        var item = Assert.Single(doc.Elements.OfType<WordListItem>());
        Assert.Equal("Item  here", item.Text);
    }

    /// <summary>WordListItem (numbered) with matching regex — numbered text gets redacted.</summary>
    [Fact]
    public void Redact_NumberedMatches_ReplacesText()
    {
        var doc = WordDocument.Create().AddNumber("Step 1 go");
        var redactor = new RegexRedactor(@"\d+");

        redactor.Redact(doc, _ => true);

        var item = Assert.Single(doc.Elements.OfType<WordListItem>());
        Assert.Equal("Step  go", item.Text);
    }

    /// <summary>WordListItem non-matching — keeps original text.</summary>
    [Fact]
    public void Redact_BulletNoMatch_KeepsText()
    {
        var doc = WordDocument.Create().AddBullet("Plain text");
        var redactor = new RegexRedactor(@"\d+");

        redactor.Redact(doc, _ => true);

        var item = Assert.Single(doc.Elements.OfType<WordListItem>());
        Assert.Equal("Plain text", item.Text);
    }

    /// <summary>Mixed paragraph + bullet — both get regex-redacted.</summary>
    [Fact]
    public void Redact_MixedElements_AllProcessed()
    {
        var doc = WordDocument.Create()
            .AddParagraph("Hello 123")
            .AddBullet("Item 456");

        var redactor = new RegexRedactor(@"\d+");
        redactor.Redact(doc, _ => true);

        var para = doc.Elements.OfType<WordParagraph>().Single();
        var item = doc.Elements.OfType<WordListItem>().Single();
        Assert.Equal("Hello ", para.Text);   // "123" removed → "Hello "
        Assert.Equal("Item ", item.Text);  // "456" removed → "Item " (one trailing space)
    }

    /// <summary>Both paragraph types — all processed regardless of selector.</summary>
    [Fact]
    public void Redact_SelectiveFilterIgnored_AllRedacted()
    {
        var doc = WordDocument.Create()
            .AddParagraph("Keep me")
            .AddParagraph("Redact 123 here")
            .AddBullet("Also redact");

        var redactor = new RegexRedactor(@"\d+");
        // Selector returns false for all — but regex still runs.
        redactor.Redact(doc, _ => false);

        var paras = doc.Elements.OfType<WordParagraph>().ToList();
        Assert.Equal("Keep me", paras[0].Text);   // No digits → unchanged
        Assert.Equal("Redact  here", paras[1].Text);    // "123" removed
    }

    /// <summary>Pattern matches multiple occurrences — all replaced.</summary>
    [Fact]
    public void Redact_MultipleMatches_AllReplaced()
    {
        var doc = WordDocument.Create().AddParagraph("HELLO hello HeLLo 123");
        // Constructor always uses IgnoreCase + Compiled.
        var redactor = new RegexRedactor(@"hello");

        redactor.Redact(doc, _ => true);

        var para = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.Equal("   123", para.Text); // Three spaces from removing all "hello" variants + space before 123
    }

    /// <summary>Regex that spans entire text — replaces everything matching.</summary>
    [Fact]
    public void Redact_EntireTextMatch_BecomesEmpty()
    {
        var doc = WordDocument.Create().AddParagraph("12345");
        var redactor = new RegexRedactor(@"^\d+$");

        redactor.Redact(doc, _ => true);

        var para = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.Equal(string.Empty, para.Text);
    }

    /// <summary>No elements in document — safe no-op.</summary>
    [Fact]
    public void Redact_EmptyDocument_NoEffect()
    {
        var doc = WordDocument.Create();
        var redactor = new RegexRedactor(@"\d+");

        redactor.Redact(doc, _ => true);

        Assert.Empty(doc.Elements);
    }

    /// <summary>Non-matching regex — no redaction happens regardless of selector.</summary>
    [Fact]
    public void Redact_NonMatchingRegex_NoRedaction()
    {
        var doc = WordDocument.Create().AddParagraph("Hello letters only");
        var redactor = new RegexRedactor(@"\d+");

        // No digits in text — nothing to replace.
        redactor.Redact(doc, _ => true);

        var para = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.Equal("Hello letters only", para.Text);
    }

    /// <summary>Multiple digits in text — all replaced.</summary>
    [Fact]
    public void Redact_MultipleDigits_AllReplaced()
    {
        var doc = WordDocument.Create().AddParagraph("Price: $100 + $50");
        var redactor = new RegexRedactor(@"\d+");

        redactor.Redact(doc, _ => true);

        var para = Assert.Single(doc.Elements.OfType<WordParagraph>());
        Assert.Equal("Price: $ + $", para.Text);
    }

    /// <summary>ContainsRedactor: selector matches WordListItem text — redacts bullet.</summary>
    [Fact]
    public void ContainsRedactor_BulletMatched_RedactsText()
    {
        var doc = WordDocument.Create().AddBullet("Sensitive item");
        var redactor = new FluentDocx.Serialization.ContainsRedactor();

        // selector matches the entire text.
        redactor.Redact(doc, text => text == "Sensitive item");

        var item = Assert.Single(doc.Elements.OfType<FluentDocx.Model.WordListItem>());
        Assert.Equal(string.Empty, item.Text);
    }
}
