using FluentDocx.Model;

namespace FluentDocx.Operations;

/// <summary>
/// Covers <see cref="DocumentCompare"/> — a positional report of how two documents
/// differ. Pairing is by position, not by identity; that is stated on
/// <see cref="DocumentComparison"/> and these tests pin it.
/// </summary>
public class DocumentCompareTests
{
    [Fact]
    public void Compare_IdenticalDocuments_AreIdentical()
    {
        var left = WordDocument.Create().AddParagraph("same").AddParagraph("content");
        var right = WordDocument.Create().AddParagraph("same").AddParagraph("content");

        var result = left.CompareWith(right);

        Assert.True(result.IsIdentical);
        Assert.Empty(result.Added);
        Assert.Empty(result.Removed);
        Assert.Empty(result.Changed);
    }

    [Fact]
    public void Compare_DifferentTextAtTheSamePosition_IsChanged()
    {
        var left = WordDocument.Create().AddParagraph("before");
        var right = WordDocument.Create().AddParagraph("after");

        var result = left.CompareWith(right);

        Assert.False(result.IsIdentical);
        Assert.Single(result.Changed);
        Assert.Contains("before", result.Changed[0], StringComparison.Ordinal);
        Assert.Contains("after", result.Changed[0], StringComparison.Ordinal);
    }

    [Fact]
    public void Compare_ExtraElementInRight_IsAdded()
    {
        var left = WordDocument.Create().AddParagraph("one");
        var right = WordDocument.Create().AddParagraph("one").AddParagraph("two");

        var result = left.CompareWith(right);

        Assert.False(result.IsIdentical);
        Assert.Equal(["paragraph: two"], result.Added);
        Assert.Empty(result.Removed);
    }

    [Fact]
    public void Compare_ExtraElementInLeft_IsRemoved()
    {
        var left = WordDocument.Create().AddParagraph("one").AddParagraph("two");
        var right = WordDocument.Create().AddParagraph("one");

        var result = left.CompareWith(right);

        Assert.Equal(["paragraph: two"], result.Removed);
        Assert.Empty(result.Added);
    }

    [Fact]
    public void Compare_DifferentElementKinds_AreChanged()
    {
        // Same text, different kind: a bullet is not a paragraph, so this is a change.
        var left = WordDocument.Create().AddParagraph("text");
        var right = WordDocument.Create().AddBullet("text");

        var result = left.CompareWith(right);

        Assert.Single(result.Changed);
        Assert.Contains("paragraph", result.Changed[0], StringComparison.Ordinal);
        Assert.Contains("bullet", result.Changed[0], StringComparison.Ordinal);
    }

    [Fact]
    public void Compare_ElementsWithoutText_ContributeAMarker()
    {
        var left = WordDocument.Create().AddImage(Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVQI12NgAAIABQAB" +
            "Nl7BcQAAAABJRU5ErkJggg=="), "png");
        var right = WordDocument.Create().AddImage(Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVQI12NgAAIABQAB" +
            "Nl7BcQAAAABJRU5ErkJggg=="), "png");

        var result = left.CompareWith(right);

        // Same bytes and format: the marker matches, so the documents are identical.
        Assert.True(result.IsIdentical);

        var different = WordDocument.Create().AddParagraph("not an image");
        Assert.False(left.CompareWith(different).IsIdentical);
    }

    [Fact]
    public void Compare_TableContributesItsCellText()
    {
        var left = WordDocument.Create().AddTable(t => t.AddRow("a", "b"));
        var right = WordDocument.Create().AddTable(t => t.AddRow("a", "b"));

        Assert.True(left.CompareWith(right).IsIdentical);

        var differentCells = WordDocument.Create().AddTable(t => t.AddRow("a", "c"));
        Assert.False(left.CompareWith(differentCells).IsIdentical);

        var fewerRows = WordDocument.Create().AddTable(t => t.AddRow("a"));
        Assert.False(left.CompareWith(fewerRows).IsIdentical);
    }

    [Fact]
    public void Compare_EmptyDocuments_AreIdentical()
    {
        Assert.True(WordDocument.Create().CompareWith(WordDocument.Create()).IsIdentical);
    }

    [Fact]
    public void Compare_EveryElementKind_IsDescribed()
    {
        // One of each element, compared against nothing: every kind must contribute a
        // description, or a difference in that kind would go unreported.
        var full = WordDocument.Create();
        full.AddParagraph("paragraph");
        full.AddBullet("bullet");
        full.AddNumber("number");
        full.AddHyperlink("hyperlink", "https://example.com");
        full.AddFootnote("footnote");
        full.AddEndnote("endnote");
        full.AddComment("comment");
        full.AddElements(
        [
            new WordBookmark("bookmark", "bookmark text"),
            new WordField(WordFieldKind.Page),
            new WordContentControl("tag", "alias", "content control"),
        ]);
        full.AddImage(Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVQI12NgAAIABQAB" +
            "Nl7BcQAAAABJRU5ErkJggg=="), "png");
        full.AddTable(t => t.AddRow("table"));
        full.AddSection();

        var result = full.CompareWith(WordDocument.Create());

        Assert.Equal(full.Elements.Count, result.Removed.Count);
        Assert.All(result.Removed, description => Assert.False(string.IsNullOrWhiteSpace(description)));
    }

    [Fact]
    public void Compare_Null_Throws()
    {
        var doc = WordDocument.Create();

        Assert.Throws<ArgumentNullException>(() => doc.CompareWith(null!));
        Assert.Throws<ArgumentNullException>(() => DocumentCompare.Compare(null!, doc));
    }
}