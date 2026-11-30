using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// Edge-case tests for OpenXmlDocxLoader targeting untested branches.
/// </summary>
public class OpenXmlDocxLoaderEdgeTests
{
    /// <summary>
    /// Load with an empty stream — FileFormatException propagates from underlying packaging.
    /// </summary>
    [Fact]
    public void Load_EmptyStream_ThrowsFileFormatException()
    {
        using var ms = new MemoryStream();

        var loader = new OpenXmlDocxLoader();
        Assert.Throws<FileFormatException>(() => loader.Load(WordDocument.Create(), ms));
    }

    /// <summary>
    /// Load with invalid binary stream — FileFormatException propagates from packaging.
    /// </summary>
    [Fact]
    public void Load_InvalidBinary_ThrowsFileFormatException()
    {
        using var ms = new MemoryStream(new byte[] { 0x00, 0x01, 0x02, 0x03, 0x04, 0x05 });

        var loader = new OpenXmlDocxLoader();
        Assert.Throws<FileFormatException>(() => loader.Load(WordDocument.Create(), ms));
    }

    /// <summary>
    /// Load extracts text from a paragraph with multiple runs — joins across runs.
    /// </summary>
    [Fact]
    public void Load_MultipleRuns_JoinsText()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var pProps = new ParagraphProperties();
            var p = new Paragraph(pProps);

            var r1Run = new Run();
            r1Run.Append(new Text("Hello") { Space = SpaceProcessingModeValues.Preserve });
            p.Append(r1Run);

            var r2Run = new Run();
            r2Run.Append(new Text(" World") { Space = SpaceProcessingModeValues.Preserve });
            p.Append(r2Run);

            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.Equal("Hello World", paragraphs[0].Text);
    }

    /// <summary>
    /// Load with a paragraph that has no runs — should produce empty paragraph.
    /// </summary>
    [Fact]
    public void Load_NoRuns_EmitsEmptyParagraph()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var pProps = new ParagraphProperties();
            var p = new Paragraph(pProps);
            // No runs — empty paragraph.

            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.Equal(string.Empty, paragraphs[0].Text);
    }

    /// <summary>
    /// Load extracts heading level 9 (max valid) — exercises boundary detection.
    /// </summary>
    [Fact]
    public void Load_Heading9_Detected()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var pProps = new ParagraphProperties
            {
                ParagraphStyleId = new ParagraphStyleId { Val = "Heading9" }
            };
            var p = new Paragraph(pProps);
            p.Append(new Run(new Text("Level 9") { Space = SpaceProcessingModeValues.Preserve }));

            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.Equal(9, paragraphs[0].HeadingLevel);
    }

    /// <summary>
    /// Load with Justification.Justify — exercises the "both" branch in ExtractParagraph.
    /// </summary>
    [Fact]
    public void Load_JustifyAlignment_ProducesJustify()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var pProps = new ParagraphProperties
            {
                Justification = new Justification { Val = JustificationValues.Both }
            };
            var p = new Paragraph(pProps);
            p.Append(new Run(new Text("Justified") { Space = SpaceProcessingModeValues.Preserve }));

            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.Equal(WordAlignment.Justify, paragraphs[0].Alignment);
    }

    /// <summary>
    /// Load with ExtractProperties when Created is set — exercises the DateTime cast branch.
    /// </summary>
    [Fact]
    public void ExtractProperties_CreatedSet_ReturnsDateTime()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());
            doc.PackageProperties.Creator = "Test Author";
            doc.PackageProperties.Created = new DateTime(2025, 1, 1);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var loader = new OpenXmlDocxLoader();
        var props = loader.ExtractProperties(ms);

        Assert.Equal("Test Author", props.Author);
        Assert.True(props.Created.HasValue);
        Assert.Equal(new DateTime(2025, 1, 1), props.Created.Value.Date);
    }

    /// <summary>
    /// Load paragraph with no paragraph properties — should not throw.
    /// </summary>
    [Fact]
    public void Load_ParagraphNoProperties_Succeeds()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var p = new Paragraph();
            p.Append(new Run(new Text("No props") { Space = SpaceProcessingModeValues.Preserve }));

            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.Equal("No props", paragraphs[0].Text);
        Assert.Null(paragraphs[0].HeadingLevel);
        Assert.Null(paragraphs[0].Alignment);
    }

    /// <summary>
    /// Load extracts spacing from a paragraph with only Before set.
    /// </summary>
    [Fact]
    public void Load_SpacingOnlyBefore_EmitsBefore()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var pProps = new ParagraphProperties
            {
                SpacingBetweenLines = new SpacingBetweenLines { Before = "480" }
            };
            var p = new Paragraph(pProps);
            p.Append(new Run(new Text("Before-only") { Space = SpaceProcessingModeValues.Preserve }));

            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.True(paragraphs[0].SpacingBefore > 0);
        Assert.Null(paragraphs[0].SpacingAfter);
    }

    /// <summary>
    /// Load paragraph with font but no text — edge case for run properties.
    /// </summary>
    [Fact]
    public void Load_RunWithFontOnly_NoText_EmitsEmpty()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var pProps = new ParagraphProperties();
            var p = new Paragraph(pProps);

            var rRun = new Run();
            rRun.Append(new Bold());
            // No Text element — just formatting, no content.

            p.Append(rRun);
            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        Assert.NotNull(target.Elements);
    }

    /// <summary>
    /// Load with multiple headings of different levels — order preserved.
    /// </summary>
    [Fact]
    public void Load_MultipleHeadings_PreservesOrder()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            // Heading 1
            var p1Props = new ParagraphProperties
            {
                ParagraphStyleId = new ParagraphStyleId { Val = "Heading1" }
            };
            var p1 = new Paragraph(p1Props);
            p1.Append(new Run(new Text("H1") { Space = SpaceProcessingModeValues.Preserve }));

            // Heading 2
            var p2Props = new ParagraphProperties
            {
                ParagraphStyleId = new ParagraphStyleId { Val = "Heading2" }
            };
            var p2 = new Paragraph(p2Props);
            p2.Append(new Run(new Text("H2") { Space = SpaceProcessingModeValues.Preserve }));

            // Plain paragraph
            var p3Props = new ParagraphProperties();
            var p3 = new Paragraph(p3Props);
            p3.Append(new Run(new Text("Plain") { Space = SpaceProcessingModeValues.Preserve }));

            mainPart.Document.Body!.Append(p1, p2, p3);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Equal(3, paragraphs.Count);
        Assert.Equal(1, paragraphs[0].HeadingLevel);
        Assert.Equal(2, paragraphs[1].HeadingLevel);
        Assert.Null(paragraphs[2].HeadingLevel);
    }

    /// <summary>
    /// Load with a paragraph containing both bold and font-size — both extracted.
    /// </summary>
    [Fact]
    public void Load_RichFormattedRun_ExtractsAllProperties()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var pProps = new ParagraphProperties();
            var p = new Paragraph(pProps);

            var rRun = new Run();
            var rProps = new RunProperties();
            rProps.Append(new Bold());
            rProps.Append(new Italic());
            rProps.Append(new FontSize { Val = "36" }); // 18pt
            rProps.Append(new DocumentFormat.OpenXml.Wordprocessing.RunFonts { Ascii = "Georgia" });
            rRun.Append(rProps);
            rRun.Append(new Text("Rich") { Space = SpaceProcessingModeValues.Preserve });

            p.Append(rRun);
            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.True(paragraphs[0].Bold);
        Assert.True(paragraphs[0].Italic);
        Assert.Equal(18.0, paragraphs[0].FontSize);
        Assert.Equal("Georgia", paragraphs[0].FontName);
    }

    /// <summary>
    /// Load with a run that has null text — should not throw.
    /// </summary>
    [Fact]
    public void Load_RunWithNullText_EmitsEmptyParagraph()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());

            var pProps = new ParagraphProperties();
            var p = new Paragraph(pProps);

            var rRun = new Run();
            // Text element with null — should be skipped by the loader.
            rRun.Append(new Text(null!));

            p.Append(rRun);
            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        var paragraphs = target.Elements.OfType<WordParagraph>().ToList();
        Assert.Single(paragraphs);
        Assert.Equal(string.Empty, paragraphs[0].Text);
    }

    /// <summary>
    /// ExtractProperties with no creator set — returns null author.
    /// </summary>
    [Fact]
    public void ExtractProperties_NoCreator_ReturnsNullAuthor()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());
            // No Creator set.
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var loader = new OpenXmlDocxLoader();
        var props = loader.ExtractProperties(ms);

        Assert.Null(props.Author);
        Assert.Null(props.Title);
    }

    /// <summary>
    /// Load with an empty body — should produce empty document.
    /// </summary>
    [Fact]
    public void Load_EmptyBody_NoElements()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());
            // No paragraphs in body.
            mainPart.Document.Save();
        }

        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        var loader = new OpenXmlDocxLoader();
        loader.Load(target, ms);

        Assert.Empty(target.Elements);
    }
}
