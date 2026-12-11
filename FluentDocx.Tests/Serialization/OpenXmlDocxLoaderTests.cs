using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

public class OpenXmlDocxLoaderTests
{
    /// <summary>Creates a .docx in memory with known content for testing the loader.</summary>
    private static byte[] CreateTestDocx()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            // Paragraph 1: "First paragraph" — bold + italic + heading 1.
            var p1Props = new ParagraphProperties
            {
                Justification = new Justification { Val = JustificationValues.Center }
            };
            var p1 = new Paragraph(p1Props);
            var r1Run = new Run();
            var r1Props = new RunProperties();
            r1Props.Append(new Bold());
            r1Props.Append(new Italic());
            r1Props.Append(new FontSize { Val = "28" }); // 14pt * 2
            r1Props.Append(new DocumentFormat.OpenXml.Wordprocessing.RunFonts { Ascii = "Arial" });
            var r1Text = new Text("First paragraph") { Space = SpaceProcessingModeValues.Preserve };
            r1Run.Append(r1Props);
            r1Run.Append(r1Text);
            p1.Append(r1Run);

            // Paragraph 2: "Second paragraph" — plain text, right-aligned.
            var p2Props = new ParagraphProperties
            {
                Justification = new Justification { Val = JustificationValues.Right }
            };
            var p2 = new Paragraph(p2Props);
            var r2Run = new Run();
            r2Run.Append(new Text("Second paragraph") { Space = SpaceProcessingModeValues.Preserve });
            p2.Append(r2Run);

            // Heading 3: "Section A" — heading level 3.
            var p3Props = new ParagraphProperties
            {
                ParagraphStyleId = new ParagraphStyleId { Val = "Heading3" }
            };
            var p3 = new Paragraph(p3Props);
            var r3Run = new Run();
            r3Run.Append(new Text("Section A") { Space = SpaceProcessingModeValues.Preserve });
            p3.Append(r3Run);

            mainPart.Document.Body!.Append(p1, p2, p3);
            mainPart.Document.Save();
        }

        return ms.ToArray();
    }

    /// <summary>Creates a .docx with document properties.</summary>
    private static byte[] CreateTestDocxWithProperties()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            // Set document properties before save. Keywords is read from the OPC
            // keywords field the serializer writes it to; Description is the
            // abstract, which D4.4 reads as Comments.
            doc.PackageProperties.Creator = "Test Author";
            doc.PackageProperties.Title = "Test Title";
            doc.PackageProperties.Subject = "Test Subject";
            doc.PackageProperties.Keywords = "kw1;kw2";
            doc.PackageProperties.Description = "an abstract";

            mainPart.Document.Save();
        }

        return ms.ToArray();
    }

    /// <summary>Creates a .docx with paragraph spacing for coverage.</summary>
    private static byte[] CreateTestDocxWithSpacing()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            // Paragraph with spacing before/after in twips.
            var pProps = new ParagraphProperties
            {
                Justification = new Justification { Val = JustificationValues.Center },
                SpacingBetweenLines = new SpacingBetweenLines
                {
                    Before = "480",   // 24pt
                    After = "240"     // 12pt
                }
            };
            var p = new Paragraph(pProps);
            var run = new Run();
            run.Append(new Text("Spaced paragraph") { Space = SpaceProcessingModeValues.Preserve });
            p.Append(run);

            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }

        return ms.ToArray();
    }

    [Fact]
    public void Load_EmptyDocx_NoCrash()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();

        // Should not throw on empty document.
        loader.Load(target, ms);

        Assert.Empty(target.Elements);
    }

    [Fact]
    public void Load_PopulatedDocx_ReadsParagraphs()
    {
        var bytes = CreateTestDocx();

        using var ms = new MemoryStream(bytes);
        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();

        loader.Load(target, ms);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Equal(3, paragraphs.Count);

        // Paragraph 1: bold + italic + heading 1.
        Assert.Equal("First paragraph", paragraphs[0].Text);
        Assert.True(paragraphs[0].Bold);
        Assert.True(paragraphs[0].Italic);
        Assert.Equal(14.0, paragraphs[0].FontSize);
        Assert.Equal("Arial", paragraphs[0].FontName);
        Assert.Equal(WordAlignment.Center, paragraphs[0].Alignment);

        // Paragraph 2: plain text, right-aligned.
        Assert.Equal("Second paragraph", paragraphs[1].Text);
        Assert.False(paragraphs[1].Bold);
        Assert.False(paragraphs[1].Italic);
        Assert.Equal(WordAlignment.Right, paragraphs[1].Alignment);

        // Paragraph 3: heading level 3.
        Assert.Equal("Section A", paragraphs[2].Text);
        Assert.Equal(3, paragraphs[2].HeadingLevel);
    }

    [Fact]
    public void Load_NullTarget_Throws()
        => Assert.Throws<ArgumentNullException>(() =>
            new OpenXmlDocxLoader().Load(null!, new MemoryStream()));

    [Fact]
    public void Load_NullStream_Throws()
        => Assert.Throws<ArgumentNullException>(() =>
            new OpenXmlDocxLoader().Load(WordDocument.Create(), null!));

    [Fact]
    public void ExtractProperties_ReadsMetadata()
    {
        var bytes = CreateTestDocxWithProperties();

        using var ms = new MemoryStream(bytes);
        var loader = new OpenXmlDocxLoader();
        var props = loader.ExtractProperties(ms);

        Assert.Equal("Test Author", props.Author);
        Assert.Equal("Test Title", props.Title);
        Assert.Equal("Test Subject", props.Subject);
        Assert.Equal("kw1;kw2", props.Keywords);
        Assert.Equal("an abstract", props.Comments);
    }

    [Fact]
    public void ExtractProperties_EmptyDocx_ReturnsEmptyProps()
    {
        var bytes = CreateTestDocx();

        using var ms = new MemoryStream(bytes);
        var loader = new OpenXmlDocxLoader();
        var props = loader.ExtractProperties(ms);

        // Properties should be null/empty for a doc with no metadata.
        Assert.Null(props.Author);
        Assert.Null(props.Title);
    }

    [Fact]
    public void ExtractProperties_NullStream_Throws()
        => Assert.Throws<ArgumentNullException>(() =>
            new OpenXmlDocxLoader().ExtractProperties(null!));

    [Fact]
    public void WordDocument_Load_FromPath_ReadsParagraphs()
    {
        var bytes = CreateTestDocx();
        var tempPath = Path.GetTempFileName() + ".docx";
        try
        {
            File.WriteAllBytes(tempPath, bytes);

            var doc = WordDocument.Load(tempPath);
            var paragraphs = doc.Elements.OfType<WordParagraph>().ToList();

            Assert.Equal(3, paragraphs.Count);
            Assert.Equal("First paragraph", paragraphs[0].Text);
            Assert.True(paragraphs[0].Bold);
            Assert.Equal("Section A", paragraphs[2].Text);
            Assert.Equal(3, paragraphs[2].HeadingLevel);
        }
        finally
        {
            if (File.Exists(tempPath))
                File.Delete(tempPath);
        }
    }

    [Fact]
    public void WordDocument_Load_FromStream_ReadsParagraphs()
    {
        var bytes = CreateTestDocx();

        using var ms = new MemoryStream(bytes);
        var doc = WordDocument.Load(ms);
        var paragraphs = doc.Elements.OfType<WordParagraph>().ToList();

        Assert.Equal(3, paragraphs.Count);
        Assert.Equal("Second paragraph", paragraphs[1].Text);
    }

    [Fact]
    public void WordDocument_Load_NullPath_Throws()
        => Assert.Throws<ArgumentNullException>(() => WordDocument.Load((string)null!));

    [Fact]
    public void Load_RoundTrip_SaveAndReload_ProducesSameContent()
    {
        // Step 1: Load a doc via FluentDocx API.
        var bytes = CreateTestDocx();

        // Step 2: Load it into WordDocument.
        using var ms1 = new MemoryStream(bytes);
        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms1);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Equal(3, paragraphs.Count);

        // Step 3: Save to file and reload — verify element count is preserved.
        var tempPath = Path.GetTempFileName() + ".docx";
        try
        {
            target.SaveAs(tempPath);

            var loadedBytes = File.ReadAllBytes(tempPath);
            var reloaded = WordDocument.Create();
            loader.Load(reloaded, new MemoryStream(loadedBytes));

            var reloadedParagraphs = reloaded.Elements.OfType<WordParagraph>().ToList();
            Assert.Equal(3, reloadedParagraphs.Count);
        }
        finally
        {
            if (File.Exists(tempPath))
                File.Delete(tempPath);
        }
    }

    [Fact]
    public void Load_PopulatedDocx_ExtractsSpacing()
    {
        var bytes = CreateTestDocxWithSpacing();

        using var ms = new MemoryStream(bytes);
        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.Equal("Spaced paragraph", paragraphs[0].Text);
        Assert.True(paragraphs[0].SpacingBefore > 0, "Before spacing should be extracted");
        Assert.True(paragraphs[0].SpacingAfter > 0, "After spacing should be extracted");
    }

    [Fact]
    public void Load_BulletDocx_ExtractsTheLevelsMarkerGlyphAndFont()
    {
        // Round-trip: the serializer states level zero's marker as the Symbol bullet
        // (F0B7) in the Symbol family, and the loader reads it back so a reloaded
        // document draws the marker Word draws rather than the engine's own bullet.
        var tempPath = Path.GetTempFileName() + ".docx";
        try
        {
            using (var doc = WordDocument.Create())
            {
                doc.AddBullet("first");
                doc.SaveAs(tempPath);
            }

            using var reloaded = WordDocument.Load(tempPath);

            var item = Assert.Single(reloaded.Elements.OfType<WordListItem>());
            Assert.Equal("\uF0B7", item.MarkerGlyph);
            Assert.Equal("Symbol", item.MarkerFontName);
        }
        finally
        {
            File.Delete(tempPath);
        }
    }
}
