using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// Integration tests for v4 features: Load, Append, Merge, Redact.
/// All tests use only public API to test real user-facing behavior.
/// </summary>
public class V4IntegrationTests
{
    #region Helper — create a minimal .docx with known content

    private static byte[] CreateMinimalDocx(string text)
    {
        using var ms = new System.IO.MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body());
            var pProps = new ParagraphProperties();
            var p = new Paragraph(pProps);
            var run = new Run();
            run.Append(new Text(text)
                { Space = SpaceProcessingModeValues.Preserve });
            p.Append(run);
            mainPart.Document.Body!.Append(p);
            mainPart.Document.Save();
        }
        return ms.ToArray();
    }

    #endregion

    #region Append tests

    [Fact]
    public void Append_TwoDocuments_MergesElements()
    {
        var doc = WordDocument.Create().AddParagraph("First");

        using var other = WordDocument.Create().AddParagraph("Second");
        doc.Append(other);

        Assert.Equal(2, doc.Elements.Count);
        var paras = doc.Elements.OfType<WordParagraph>().ToList();
        Assert.Equal(2, paras.Count);
        Assert.Equal("First", paras[0].Text);
        Assert.Equal("Second", paras[1].Text);
    }

    [Fact]
    public void Append_MixedTypes_PreservesAll()
    {
        var doc = WordDocument.Create()
            .AddParagraph("Para")
            .AddHeading("H1", 1);

        using var other = WordDocument.Create()
            .AddBullet("Item")
            .AddSection();

        doc.Append(other);
        Assert.Equal(4, doc.Elements.Count);
    }

    [Fact]
    public void Append_NullOther_ThrowsArgumentNullException()
    {
        var doc = WordDocument.Create();
        Assert.Throws<ArgumentNullException>(() => doc.Append(null!));
    }

    [Fact]
    public void Append_PreservesFormatting()
    {
        using var other = WordDocument.Create()
            .AddParagraph(p => { p.Text = "Bold"; p.Bold = true; });

        var doc = WordDocument.Create().AddParagraph("A");
        doc.Append(other);

        var boldPara = Assert.Single(
            doc.Elements.OfType<WordParagraph>(), p => p.Bold);
        Assert.Equal("Bold", boldPara.Text);
    }

    #endregion

    #region Merge(params string[]) tests

    [Fact]
    public void Merge_SingleFile_ReturnsLoadedDoc()
    {
        var bytes = CreateMinimalDocx("Only content");
        var tempPath = Path.GetTempFileName() + ".docx";
        try
        {
            File.WriteAllBytes(tempPath, bytes);
            var merged = WordDocument.Merge(tempPath);

            Assert.Single(merged.Elements.OfType<WordParagraph>());
            Assert.Equal("Only content",
                merged.Elements.OfType<WordParagraph>()
                .Single().Text);
        }
        finally
        {
            if (File.Exists(tempPath)) File.Delete(tempPath);
        }
    }

    [Fact]
    public void Merge_TwoFiles_ElementsSummed()
    {
        var bytesA = CreateMinimalDocx("From A");
        var bytesB = CreateMinimalDocx("From B");
        var pathA = Path.GetTempFileName() + ".docx";
        var pathB = Path.GetTempFileName() + ".docx";
        try
        {
            File.WriteAllBytes(pathA, bytesA);
            File.WriteAllBytes(pathB, bytesB);

            var merged = WordDocument.Merge(pathA, pathB);

            Assert.Equal(2, merged.Elements.OfType<WordParagraph>()
                .Count());
            var texts = merged.Elements.OfType<WordParagraph>()
                .Select(p => p.Text).ToList();
            Assert.Contains("From A", texts);
            Assert.Contains("From B", texts);
        }
        finally
        {
            if (File.Exists(pathA)) File.Delete(pathA);
            if (File.Exists(pathB)) File.Delete(pathB);
        }
    }

    [Fact]
    public void Merge_EmptyArray_ThrowsArgumentException()
    {
        Assert.Throws<ArgumentException>(() => WordDocument.Merge());
        Assert.Throws<ArgumentException>(
            () => WordDocument.Merge(Array.Empty<string>()));
    }

    [Fact]
    public void Merge_NullArray_ThrowsArgumentNullException()
        => Assert.Throws<ArgumentNullException>(
            () => WordDocument.Merge((string[])null!));

    [Fact]
    public void Merge_RoundTrip_SaveAndReload_PreservesElements()
    {
        var bytesA = CreateMinimalDocx("Merged A");
        var bytesB = CreateMinimalDocx("Merged B");

        var pathA = Path.GetTempFileName() + ".docx";
        var pathB = Path.GetTempFileName() + ".docx";
        var outputPath = Path.GetTempFileName() + ".docx";
        try
        {
            File.WriteAllBytes(pathA, bytesA);
            File.WriteAllBytes(pathB, bytesB);

            var merged = WordDocument.Merge(pathA, pathB);
            merged.SaveAs(outputPath);
            Assert.True(File.Exists(outputPath));

            var reloaded = WordDocument.Load(outputPath);
            Assert.Equal(merged.Elements.Count, reloaded.Elements.Count);
        }
        finally
        {
            if (File.Exists(pathA)) File.Delete(pathA);
            if (File.Exists(pathB)) File.Delete(pathB);
            if (File.Exists(outputPath)) File.Delete(outputPath);
        }
    }

    #endregion

    #region Redact tests

    [Fact]
    public void Redact_ExactMatch_RemovesMatchingText()
    {
        var doc = WordDocument.Create(Redaction(exact: true))
            .AddParagraph("CONFIDENTIAL")
            .AddParagraph("Safe paragraph");

        doc.Redact(x => x == "CONFIDENTIAL");

        var paras = doc.Elements.OfType<WordParagraph>().ToList();
        Assert.Equal("", paras[0].Text);           // Redacted.
        Assert.Equal("Safe paragraph", paras[1].Text);
    }

    [Fact]
    public void Redact_ContainsMatch_ClearsFullText()
    {
        var doc = WordDocument.Create(Redaction(exact: false))
            .AddParagraph("The SECRET document");

        // The redactor evaluates the selector on each element.
        // When selector returns true, it clears the full text.
        doc.Redact(x => x.Contains("SECRET"));

        Assert.Equal("",  // Full text cleared by ContainsRedactor.
            doc.Elements.OfType<WordParagraph>()
            .Single().Text);
    }

    [Fact]
    public void Redact_NoMatch_PreservesAll()
    {
        var doc = WordDocument.Create(Redaction(exact: false))
            .AddParagraph("Hello world");

        doc.Redact(x => x.Contains("XXX"));  // No match.

        Assert.Equal(
            "Hello world",
            doc.Elements.OfType<WordParagraph>().Single().Text);
    }

    [Fact]
    public void Redact_NullSelector_ThrowsArgumentNullException()
    {
        var doc = WordDocument.Create();
        Assert.Throws<ArgumentNullException>(() => doc.Redact(null!));
    }

    [Fact]
    public void Redact_AfterLoad_PreservesAndRedacts()
    {
        var bytes = CreateMinimalDocx("CONFIDENTIAL DATA");
        var tempPath = Path.GetTempFileName() + ".docx";
        try
        {
            File.WriteAllBytes(tempPath, bytes);

            var doc = WordDocument.Load(tempPath, Redaction(exact: true));
            doc.Redact(x => x == "CONFIDENTIAL DATA");

            var para = Assert.Single(
                doc.Elements.OfType<WordParagraph>());
            Assert.Equal("", para.Text);  // Redacted.
        }
        finally
        {
            if (File.Exists(tempPath)) File.Delete(tempPath);
        }
    }

    [Fact]
    public void Redact_ListItems_AreRedacted()
    {
        var doc = WordDocument.Create(Redaction(exact: true))
            .AddBullet("SECRET")
            .AddParagraph("Safe");

        doc.Redact(x => x == "SECRET");

        var item = Assert.Single(doc.Elements.OfType<WordListItem>());
        Assert.Equal("", item.Text);  // Redacted.
    }

    /// <summary>
    /// Redaction is configured per document, so the strategy travels with the document
    /// it belongs to rather than being assigned to a process-wide holder.
    /// </summary>
    private static EngineOptions Redaction(bool exact) =>
        EngineOptions.Default with
        {
            Redactor = exact
                ? (Func<IDocxRedactor>)(() => new ExactMatchRedactor())
                : (() => new ContainsRedactor())
        };

    #endregion

    #region Load → Replace → Save pipeline

    [Fact]
    public void Pipeline_LoadReplaceSave_ProducesValidDocx()
    {
        var bytes = CreateMinimalDocx("Hello {{Name}}");
        var tempInput = Path.GetTempFileName() + ".docx";
        var tempOutput = Path.GetTempFileName() + ".docx";
        try
        {
            File.WriteAllBytes(tempInput, bytes);

            var doc = WordDocument.Load(tempInput);
            doc.Replace("Name", "Alice");
            doc.SaveAs(tempOutput);

            Assert.True(File.Exists(tempOutput));

            // Reload and verify the replacement.
            var reloaded = WordDocument.Load(tempOutput);
            var para = Assert.Single(
                reloaded.Elements.OfType<WordParagraph>());
            Assert.Equal("Hello Alice", para.Text);
        }
        finally
        {
            if (File.Exists(tempInput)) File.Delete(tempInput);
            if (File.Exists(tempOutput)) File.Delete(tempOutput);
        }
    }

    [Fact]
    public void Pipeline_MergeReplaceSave_ProducesCombinedDoc()
    {
        var bytesA = CreateMinimalDocx("Part A");
        var bytesB = CreateMinimalDocx("Part B {{Suffix}}");
        var pathA = Path.GetTempFileName() + ".docx";
        var pathB = Path.GetTempFileName() + ".docx";
        var output = Path.GetTempFileName() + ".docx";
        try
        {
            File.WriteAllBytes(pathA, bytesA);
            File.WriteAllBytes(pathB, bytesB);

            var doc = WordDocument.Merge(pathA, pathB);
            doc.Replace("Suffix", "DONE");
            doc.SaveAs(output);

            Assert.True(File.Exists(output));

            var reloaded = WordDocument.Load(output);
            var paras = reloaded.Elements.OfType<WordParagraph>()
                .ToList();
            Assert.Equal(2, paras.Count);
            Assert.Equal("Part A", paras[0].Text);
            Assert.Equal("Part B DONE", paras[1].Text);
        }
        finally
        {
            if (File.Exists(pathA)) File.Delete(pathA);
            if (File.Exists(pathB)) File.Delete(pathB);
            if (File.Exists(output)) File.Delete(output);
        }
    }

    [Fact]
    public void Pipeline_LoadRedactSave_RedactsLoadedContent()
    {
        var bytes = CreateMinimalDocx("CONFIDENTIAL REPORT");
        var tempInput = Path.GetTempFileName() + ".docx";
        var tempOutput = Path.GetTempFileName() + ".docx";
        try
        {
            File.WriteAllBytes(tempInput, bytes);

            var doc = WordDocument.Load(tempInput, Redaction(exact: true));
            doc.Redact(x => x == "CONFIDENTIAL REPORT");
            doc.SaveAs(tempOutput);

            Assert.True(File.Exists(tempOutput));

            // Reload — text should be empty.
            var reloaded = WordDocument.Load(tempOutput);
            var para = Assert.Single(
                reloaded.Elements.OfType<WordParagraph>());
            Assert.Equal("", para.Text);
        }
        finally
        {
            if (File.Exists(tempInput)) File.Delete(tempInput);
            if (File.Exists(tempOutput)) File.Delete(tempOutput);
        }
    }

    #endregion

    #region Merge<T> Disposal tests

    [Fact]
    public void Merge_DisposesPerRecord_DoesNotLeak()
    {
        var bytesA = CreateMinimalDocx("Record");
        var pathA = Path.GetTempFileName() + ".docx";
        try
        {
            File.WriteAllBytes(pathA, bytesA);

            var template = WordDocument.Load(pathA);

            // Merge writes into a directory, so the test needs one of its own. This
            // previously derived the directory from a temp *file* name, which made it
            // the system temp root — and the cleanup below then deleted every *.docx
            // in it, yanking files out from under any test that happened to hold one
            // there. Failures surfaced as FileNotFoundException in unrelated tests and
            // only when the two assemblies happened to overlap.
            var outputDir = Path.Combine(
                Path.GetTempPath(), $"fdx-merge-{Guid.NewGuid():N}");
            try
            {
                template.Merge(
                    new[] { "rec1", "rec2" },
                    (_, clone) => clone.Replace("Record", "FILLED"),
                    outputDir,
                    "docx");

                Assert.True(File.Exists(Path.Combine(outputDir, "0.docx")));
                Assert.True(File.Exists(Path.Combine(outputDir, "1.docx")));
            }
            finally
            {
                if (Directory.Exists(outputDir))
                    Directory.Delete(outputDir, recursive: true);
            }
        }
        finally
        {
            if (File.Exists(pathA)) File.Delete(pathA);
        }
    }

    #endregion
}
