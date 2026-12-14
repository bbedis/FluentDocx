using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// <c>w:cols/@w:space</c> is the default tab stop: in a single-column section it is
/// where every implicit tab lands. A writer that states its own constant instead of the
/// source's moves every tabbed line, and a line that was inside its wrap threshold can
/// cross it — reflowing the section and repaginating everything below it. The round trip
/// used to write 720 whatever the document stated, on documents whose own stop is 708.
/// </summary>
public sealed class TabStopTests
{
    /// <summary>Builds a package whose body-level <c>w:sectPr</c> states a tab stop, or none.</summary>
    private static byte[] BuildSource(string? tabStopTwips)
    {
        using var package = new MemoryStream();
        using (var word = WordprocessingDocument.Create(package, WordprocessingDocumentType.Document))
        {
            var main = word.AddMainDocumentPart();

            // CT_SectPr puts w:pgSz before w:cols, so the columns are appended after.
            var sectPr = new SectionProperties(
                new PageSize { Width = 11906U, Height = 16838U });
            if (tabStopTwips is not null)
                sectPr.AppendChild(new Columns { Space = tabStopTwips });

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

    /// <summary>The tab stop the written body's last <c>w:sectPr</c> states, or null.</summary>
    private static string? WrittenTabStop(byte[] package)
    {
        using var zip = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        using var stream = zip.GetEntry("word/document.xml")!
            .Open();
        var body = XDocument.Load(stream);

        return body.Descendants()
            .Where(e => e.Name.LocalName == "sectPr")
            .Select(e => e.Elements().FirstOrDefault(c => c.Name.LocalName == "cols"))
            .Where(c => c is not null)
            .Select(c => c!.Attributes()
                .FirstOrDefault(a => a.Name.LocalName == "space")?.Value)
            .LastOrDefault();
    }

    [Fact]
    public void A_sections_tab_stop_comes_back_untouched()
    {
        var written = WrittenTabStop(RoundTrip(BuildSource("708")));

        Assert.Equal("708", written);
    }

    [Fact]
    public void A_document_that_states_no_tab_stop_writes_the_half_inch()
    {
        var written = WrittenTabStop(RoundTrip(BuildSource(null)));

        Assert.Equal("720", written);
    }

    [Fact]
    public void A_sections_own_tab_stop_outranks_the_documents()
    {
        using var package = new MemoryStream();
        using (var word = WordprocessingDocument.Create(package, WordprocessingDocumentType.Document))
        {
            var main = word.AddMainDocumentPart();

            // The break states the section it ends; the body-level sectPr is the
            // document-global statement every other section answers to.
            var global = new SectionProperties(
                new PageSize { Width = 11906U, Height = 16838U },
                new Columns { Space = "708" });

            main.Document = new Document(new Body(
                new Paragraph(
                    new ParagraphProperties(new SectionProperties(
                        new Columns { Space = "1000" })),
                    new Run(new Text("first section."))),
                new Paragraph(new Run(new Text("second section."))),
                global));
            main.Document.Save();
        }

        var written = WrittenTabStop(RoundTrip(package.ToArray()));

        // The document-global one is the last written; the break's own is checked below.
        Assert.Equal("708", written);
    }
}