using FluentDocx.Model;
using FluentDocx.Serialization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using System.Linq;

namespace FluentDocx.Tests;

public class Diag
{
    [Fact]
    public void DumpTableBordersXml()
    {
        var ms = new MemoryStream();
        new OpenXmlDocxSerializer().Serialize(
            WordDocument.Create().AddTable(t => t.AddRow("A", "B").Borders(WordBorder.Single, WordColor.Red)), ms);
        ms.Position = 0;
        using var doc = WordprocessingDocument.Open(ms, false);
        var body = doc.MainDocumentPart!.Document!.Body!;
        var sb = new System.Text.StringBuilder();
        var tbl = body.ChildElements.First(e => e.LocalName == "tbl");
        var borders = tbl.Descendants<DocumentFormat.OpenXml.Wordprocessing.TableBorders>().First();
        sb.AppendLine("=== DESERIALIZED TABLEBORDERS CHILDREN ===");
        foreach (var c in borders.ChildElements)
            sb.AppendLine("  " + c.LocalName + " => " + c.GetType().FullName);
        var borderCount = tbl.Descendants<DocumentFormat.OpenXml.Wordprocessing.Border>().Count();
        sb.AppendLine("Descendants<Border>().Count = " + borderCount);
        System.IO.File.WriteAllText("/tmp/diag_out.txt", sb.ToString());
    }
}
