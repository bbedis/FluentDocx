using FluentDocx.Model;

namespace FluentDocx.Serialization;

public class LoaderInterfaceTests
{
    private static byte[] Render(WordDocument doc)
    {
        using var ms = new MemoryStream();
        Serializers.Docx().Serialize(doc, ms);
        return ms.ToArray();
    }

    [Fact]
    public void AbstractionsLoader_Load_PopulatesTarget()
    {
        var doc = WordDocument.Create().AddParagraph("hello").AddHeading("H", 1);
        var bytes = Render(doc);

        Abstractions.IDocxLoader loader = new OpenXmlDocxLoader();
        var target = WordDocument.Create();
        loader.Load(target, new MemoryStream(bytes));

        Assert.NotEmpty(target.Elements);
    }

    [Fact]
    public void AbstractionsLoader_ExtractProperties_ReturnsProperties()
    {
        var doc = WordDocument.Create();
        doc.Properties(p => p.Author = "Ada");
        var bytes = Render(doc);

        Abstractions.IDocxLoader loader = new OpenXmlDocxLoader();
        var props = loader.ExtractProperties(new MemoryStream(bytes));

        Assert.IsAssignableFrom<WordProperties>(props);
    }

    [Fact]
    public void RoundTrip_TableBorderStyles_LoadBack()
    {
        var doc = WordDocument.Create();
        doc.AddTable(t => t.AddRow("a").Borders(WordBorder.Double));
        doc.AddTable(t => t.AddRow("b").Borders(WordBorder.Dashed));
        doc.AddTable(t => t.AddRow("c").Borders(WordBorder.Dotted));
        doc.AddTable(t => t.AddRow("d").Borders(WordBorder.Thick));

        var bytes = Render(doc);
        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, new MemoryStream(bytes));

        var tables = target.Elements.OfType<WordTable>().ToList();
        Assert.Equal(4, tables.Count);
        Assert.Equal(WordBorder.Double, tables[0].BorderStyle);
        Assert.Equal(WordBorder.Dashed, tables[1].BorderStyle);
        Assert.Equal(WordBorder.Dotted, tables[2].BorderStyle);
        Assert.Equal(WordBorder.Thick, tables[3].BorderStyle);
    }
}