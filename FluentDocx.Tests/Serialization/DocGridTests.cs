using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// <c>w:docGrid/@w:linePitch</c> is the grid a snap-to-grid paragraph lays out on. The
/// writer used to state its own constant (360 twips, 18 pt) whatever the source said;
/// the round trip now carries the source's own pitch, and a document that states none
/// still gets Word's own default.
/// </summary>
public sealed class DocGridTests
{
    /// <summary>Builds a package whose body-level <c>w:sectPr</c> states a line pitch, or none.</summary>
    private static byte[] BuildSource(string? linePitchTwips)
    {
        using var package = new MemoryStream();
        using (var word = WordprocessingDocument.Create(package, WordprocessingDocumentType.Document))
        {
            var main = word.AddMainDocumentPart();

            // CT_SectPr puts w:pgSz before w:docGrid, so the grid is appended after.
            var sectPr = new SectionProperties(
                new PageSize { Width = 11906U, Height = 16838U });
            if (linePitchTwips is not null)
                sectPr.AppendChild(new DocGrid { LinePitch = Int32Value.FromInt32(int.Parse(linePitchTwips)) });

            main.Document = new Document(
                new Body(new Paragraph(new Run(new Text("body."))), sectPr));
            main.Document.Save();
        }

        return package.ToArray();
    }

    private static byte[] RoundTrip(byte[] source)
    {
        var loaded = WordDocument.Create();
        new OpenXmlDocxLoader().Load(loaded, new MemoryStream(source));
        using (loaded)
        {
            using var output = new MemoryStream();
            new OpenXmlDocxSerializer().Serialize(loaded, output);
            return output.ToArray();
        }
    }

    /// <summary>The line pitch the written body's last <c>w:sectPr</c> states, or null.</summary>
    private static string? WrittenLinePitch(byte[] package)
    {
        using var zip = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        using var stream = zip.GetEntry("word/document.xml")!.Open();
        var body = XDocument.Load(stream);

        return body.Descendants()
            .Where(e => e.Name.LocalName == "sectPr")
            .Select(e => e.Elements().FirstOrDefault(c => c.Name.LocalName == "docGrid"))
            .Where(c => c is not null)
            .Select(c => c!.Attributes()
                .FirstOrDefault(a => a.Name.LocalName == "linePitch")?.Value)
            .LastOrDefault();
    }

    [Fact]
    public void A_sections_line_pitch_comes_back_untouched()
    {
        var written = WrittenLinePitch(RoundTrip(BuildSource("253")));

        Assert.Equal("253", written);
    }

    [Fact]
    public void A_document_that_states_no_line_pitch_writes_eighteen_points()
    {
        var written = WrittenLinePitch(RoundTrip(BuildSource(null)));

        Assert.Equal("360", written);
    }
}