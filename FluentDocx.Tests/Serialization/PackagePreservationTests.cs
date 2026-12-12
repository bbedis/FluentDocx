using System.IO.Compression;
using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// The fidelity round trip: a loaded document's package parts that the typed model does
/// not represent — styles, settings, theme, font table, web settings — come back through
/// a re-save verbatim, so Word re-resolves the document the way the source stated it
/// instead of from FluentDocx's rebuilt layers. A created document, which never had a
/// source package, keeps the template behaviour untouched.
/// </summary>
public sealed class PackagePreservationTests
{
    private const string WNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    /// <summary>Reads one part's decompressed bytes out of a package, or throws if absent.</summary>
    private static byte[] ReadPart(byte[] package, string partName)
    {
        using var zip = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        var entry = zip.GetEntry(partName)
            ?? throw new InvalidOperationException($"Package has no '{partName}'.");
        using var stream = entry.Open();
        using var buffer = new MemoryStream();
        stream.CopyTo(buffer);
        return buffer.ToArray();
    }

    /// <summary>Finds the theme part whatever it is named, reading its bytes.</summary>
    private static byte[] ReadThemePart(byte[] package)
    {
        using var zip = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        var entry = zip.Entries.FirstOrDefault(e =>
            e.FullName.StartsWith("word/theme/", StringComparison.Ordinal));
        if (entry is null)
            throw new InvalidOperationException("Package has no theme part.");
        using var stream = entry.Open();
        using var buffer = new MemoryStream();
        stream.CopyTo(buffer);
        return buffer.ToArray();
    }

    /// <summary>Feeds one part's verbatim XML into a part being built.</summary>
    private static void Feed(OpenXmlPart part, string xml) =>
        part.FeedData(new MemoryStream(Encoding.UTF8.GetBytes(xml)));

    /// <summary>
    /// Builds a source package whose styles and settings state what FluentDocx's template
    /// would never write — a French list style over a French-document settings block.
    /// </summary>
    private static byte[] BuildSourceWithStylesAndSettings()
    {
        using var package = new MemoryStream();
        using (var word = WordprocessingDocument.Create(package, WordprocessingDocumentType.Document))
        {
            var main = word.AddMainDocumentPart();
            main.Document = new Document(new Body(new Paragraph(new Run(new Text("CV body.")))));
            main.Document.Save();

            Feed(main.AddNewPart<StyleDefinitionsPart>(),
                $"""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <w:styles xmlns:w="{WNamespace}"><w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="fr-FR"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:styleId="Paragraphedeliste"><w:name w:val="Paragraphe de liste"/><w:pPr><w:spacing w:after="120"/></w:pPr></w:style></w:styles>
                """);

            Feed(main.AddNewPart<DocumentSettingsPart>(),
                $"""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <w:settings xmlns:w="{WNamespace}"><w:defaultTabStop w:val="708"/><w:characterSpacingControl w:val="doNotCompress"/><w:hyphenationZone w:val="425"/></w:settings>
                """);
        }

        return package.ToArray();
    }

    /// <summary>
    /// Builds a source package carrying a theme, a font table and web settings — the
    /// remaining parts the round trip preserves.
    /// </summary>
    private static byte[] BuildSourceWithDesignParts()
    {
        using var package = new MemoryStream();
        using (var word = WordprocessingDocument.Create(package, WordprocessingDocumentType.Document))
        {
            var main = word.AddMainDocumentPart();
            main.Document = new Document(new Body(new Paragraph(new Run(new Text("design.")))));
            main.Document.Save();

            Feed(main.AddNewPart<ThemePart>(),
                """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Preservation"><a:themeElements><a:clrScheme name="P"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="P"><a:majorFont><a:latin typeface="PreservationSerif"/></a:majorFont><a:minorFont><a:latin typeface="PreservationSans"/></a:minorFont></a:fontScheme><a:fmtScheme name="P"><a:fillStyleLst><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>
                """);

            Feed(main.AddNewPart<FontTablePart>(),
                $"""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <w:fonts xmlns:w="{WNamespace}"><w:font w:name="PreservationFont"><w:panose1 w:val="020B0604020202020204"/><w:charset w:val="00"/></w:font></w:fonts>
                """);

            Feed(main.AddNewPart<WebSettingsPart>(),
                $"""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <w:webSettings xmlns:w="{WNamespace}"><w:optimizeForBrowser/></w:webSettings>
                """);
        }

        return package.ToArray();
    }

    [Fact]
    public void Load_Save_RoundTrip_ReturnsSourceStylesAndSettings_Verbatim()
    {
        var source = BuildSourceWithStylesAndSettings();

        var loaded = WordDocument.Create();
        new OpenXmlDocxLoader().Load(loaded, new MemoryStream(source));
        using (loaded)
        {
            using var output = new MemoryStream();
            new OpenXmlDocxSerializer().Serialize(loaded, output);
            var roundTrip = output.ToArray();

            Assert.Equal(ReadPart(source, "word/styles.xml"), ReadPart(roundTrip, "word/styles.xml"));
            Assert.Equal(ReadPart(source, "word/settings.xml"), ReadPart(roundTrip, "word/settings.xml"));
        }
    }

    [Fact]
    public void Load_Save_RoundTrip_ReturnsSourceThemeFontTableWebSettings_Verbatim()
    {
        var source = BuildSourceWithDesignParts();

        var loaded = WordDocument.Create();
        new OpenXmlDocxLoader().Load(loaded, new MemoryStream(source));
        using (loaded)
        {
            using var output = new MemoryStream();
            new OpenXmlDocxSerializer().Serialize(loaded, output);
            var roundTrip = output.ToArray();

            Assert.Equal(ReadThemePart(source), ReadThemePart(roundTrip));
            Assert.Equal(ReadPart(source, "word/fontTable.xml"), ReadPart(roundTrip, "word/fontTable.xml"));
            Assert.Equal(ReadPart(source, "word/webSettings.xml"), ReadPart(roundTrip, "word/webSettings.xml"));
        }
    }

    [Fact]
    public void CreatedDocument_Saves_WithoutASettingsPart()
    {
        using var doc = WordDocument.Create();
        doc.AddParagraph("plain");

        using var output = new MemoryStream();
        new OpenXmlDocxSerializer().Serialize(doc, output);

        using var zip = new ZipArchive(new MemoryStream(output.ToArray()), ZipArchiveMode.Read);
        Assert.Null(zip.GetEntry("word/settings.xml"));
    }

    /// <summary>
    /// Builds a source package whose lists each carry their own numbering: two abstract
    /// definitions (bullet and decimal) under numId 7 and 8, and two paragraphs pointing
    /// at them — one per list, at its own level.
    /// </summary>
    private static byte[] BuildSourceWithNumbering()
    {
        using var package = new MemoryStream();
        using (var word = WordprocessingDocument.Create(package, WordprocessingDocumentType.Document))
        {
            var main = word.AddMainDocumentPart();
            main.Document = new Document(new Body(
                new Paragraph(
                    new ParagraphProperties(
                        new NumberingProperties(
                            new NumberingLevelReference { Val = 0 },
                            new NumberingId { Val = 7 })),
                    new Run(new Text("first list"))),
                new Paragraph(
                    new ParagraphProperties(
                        new NumberingProperties(
                            new NumberingLevelReference { Val = 1 },
                            new NumberingId { Val = 8 })),
                    new Run(new Text("second list")))));
            main.Document.Save();

            Feed(main.AddNewPart<NumberingDefinitionsPart>(),
                $"""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <w:numbering xmlns:w="{WNamespace}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="&#61623;"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl><w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%2."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="7"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="8"><w:abstractNumId w:val="1"/></w:num></w:numbering>
                """);
        }

        return package.ToArray();
    }

    [Fact]
    public void Load_Save_RoundTrip_PreservesNumberingPart_AndSourceNumIds()
    {
        var source = BuildSourceWithNumbering();

        var loaded = WordDocument.Create();
        new OpenXmlDocxLoader().Load(loaded, new MemoryStream(source));
        using (loaded)
        {
            using var output = new MemoryStream();
            new OpenXmlDocxSerializer().Serialize(loaded, output);
            var roundTrip = output.ToArray();

            // The source numbering.xml comes back verbatim — neither list collapsed
            // into one abstractNum.
            Assert.Equal(
                ReadPart(source, "word/numbering.xml"),
                ReadPart(roundTrip, "word/numbering.xml"));

            // Each paragraph keeps the numId it loaded with, at its own level.
            using var package = WordprocessingDocument.Open(new MemoryStream(roundTrip), false);
            var body = package.MainDocumentPart?.Document?.Body
                ?? throw new InvalidOperationException("Round trip has no body.");
            var paragraphs = body.Elements<Paragraph>().ToList();
            Assert.Equal(2, paragraphs.Count);
            var first = paragraphs[0].ParagraphProperties!.NumberingProperties!;
            Assert.NotNull(first.NumberingId?.Val);
            Assert.Equal("7", first.NumberingId.Val!.Value.ToString());
            Assert.NotNull(first.NumberingLevelReference?.Val);
            Assert.Equal(0, first.NumberingLevelReference.Val!.Value);
            var second = paragraphs[1].ParagraphProperties!.NumberingProperties!;
            Assert.NotNull(second.NumberingId?.Val);
            Assert.Equal("8", second.NumberingId.Val!.Value.ToString());
            Assert.NotNull(second.NumberingLevelReference?.Val);
            Assert.Equal(1, second.NumberingLevelReference.Val!.Value);
        }
    }

    [Fact]
    public void Load_AddList_RoundTrip_FallsBackToRebuiltNumbering()
    {
        var source = BuildSourceWithNumbering();

        var loaded = WordDocument.Create();
        new OpenXmlDocxLoader().Load(loaded, new MemoryStream(source));
        loaded.AddBullet("a list the user added");
        using (loaded)
        {
            using var output = new MemoryStream();
            new OpenXmlDocxSerializer().Serialize(loaded, output);
            var roundTrip = output.ToArray();

            // One list arrived without a source numId: the preserved part is not
            // written — it cannot define a numId for the added list, and a dangling
            // reference would be worse than a rebuild.
            using var zip = new ZipArchive(new MemoryStream(roundTrip), ZipArchiveMode.Read);
            var entry = zip.GetEntry("word/numbering.xml")
                ?? throw new InvalidOperationException("Fallback numbering part missing.");
            using var stream = entry.Open();
            using var buffer = new MemoryStream();
            stream.CopyTo(buffer);
            var rebuilt = System.Text.Encoding.UTF8.GetString(buffer.ToArray());

            // The rebuilt part defines the numId the items reference (1, plus 2 for
            // the numbered ones), never the source's 7 or 8.
            Assert.Contains("<w:num w:numId=\"1\">", rebuilt);
            Assert.DoesNotContain("w:numId=\"7\"", rebuilt);
            Assert.DoesNotContain("w:numId=\"8\"", rebuilt);

            // The body points at the rebuilt ids — the loaded items and the added
            // bullet together — never at the source's.
            using var package = WordprocessingDocument.Open(new MemoryStream(roundTrip), false);
            var body = package.MainDocumentPart?.Document?.Body
                ?? throw new InvalidOperationException("Round trip has no body.");
            var refs = body
                .Descendants<NumberingId>()
                .Select(n => n.Val?.Value)
                .ToList();
            Assert.NotEmpty(refs);
            Assert.All(refs, id => Assert.True(id == 1 || id == 2));
        }
    }
}