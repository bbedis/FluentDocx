using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Verifies that engine strategy configuration is per document and not process-global.
/// These tests exist because configuration used to live on a <c>public static</c> holder of
/// settable <c>Func&lt;&gt;</c> properties: whoever set it last won for every consumer in the
/// process, so an engine with that surface could not be dropped into two applications at once.
/// </summary>
public class EngineOptionsTests
{
    #region Fakes

    /// <summary>Writes a fixed marker instead of a real package, so the test can prove
    /// which strategy a given document actually used.</summary>
    private sealed class MarkerDocxSerializer : IDocxSerializer
    {
        private readonly string _marker;
        public MarkerDocxSerializer(string marker) => _marker = marker;
        public void Serialize(WordDocument doc, Stream target)
        {
            ArgumentNullException.ThrowIfNull(doc);
            ArgumentNullException.ThrowIfNull(target);
            using var writer = new StreamWriter(target);
            writer.Write(_marker);
        }
    }

    private sealed class MarkerPdfExporter : IPdfExporter
    {
        private readonly string _marker;
        public MarkerPdfExporter(string marker) => _marker = marker;
        public void Export(WordDocument doc, Stream target)
        {
            ArgumentNullException.ThrowIfNull(doc);
            ArgumentNullException.ThrowIfNull(target);
            using var writer = new StreamWriter(target);
            writer.Write(_marker);
        }
    }

    /// <summary>Counts calls and adds nothing, so a test can prove the configured loader ran.</summary>
    private sealed class CountingLoader : IDocxLoader
    {
        public int LoadCalls { get; private set; }
        public void Load(WordDocument target, Stream source) => LoadCalls++;
        public WordProperties ExtractProperties(Stream source) => new();
    }

    #endregion

    [Fact]
    public void Default_UsesOpenXmlAndQuestPdf()
    {
        var options = EngineOptions.Default;

        Assert.IsType<OpenXmlDocxSerializer>(options.Docx());
        Assert.IsType<QuestPdfExporter>(options.Pdf());
        Assert.IsType<OpenXmlDocxLoader>(options.DocxLoader());
        Assert.IsType<ExactMatchRedactor>(options.Redactor());
    }

    [Fact]
    public void Default_IsASingleSharedInstance()
    {
        Assert.Same(EngineOptions.Default, EngineOptions.Default);
    }

    [Fact]
    public void TwoDocuments_ConfiguredDifferently_DoNotInterfere()
    {
        var docA = WordDocument.Create(
            EngineOptions.Default with { Docx = () => new MarkerDocxSerializer("AAAA") });
        var docB = WordDocument.Create(
            EngineOptions.Default with { Docx = () => new MarkerDocxSerializer("BBBB") });

        docA.AddParagraph("one");
        docB.AddParagraph("two");

        var pathA = Path.GetTempFileName() + ".docx";
        var pathB = Path.GetTempFileName() + ".docx";
        try
        {
            docA.SaveAs(pathA);
            docB.SaveAs(pathB);

            // Each document wrote with its own strategy. Under the old process-global holder
            // one of these would have carried the other's marker.
            Assert.Equal("AAAA", File.ReadAllText(pathA));
            Assert.Equal("BBBB", File.ReadAllText(pathB));
        }
        finally
        {
            if (File.Exists(pathA)) File.Delete(pathA);
            if (File.Exists(pathB)) File.Delete(pathB);
        }
    }

    [Fact]
    public void TwoDocuments_DifferentPdfStrategies_DoNotInterfere()
    {
        var docA = WordDocument.Create(
            EngineOptions.Default with { Pdf = () => new MarkerPdfExporter("pdf-A") });
        var docB = WordDocument.Create(
            EngineOptions.Default with { Pdf = () => new MarkerPdfExporter("pdf-B") });

        var pathA = Path.GetTempFileName() + ".pdf";
        var pathB = Path.GetTempFileName() + ".pdf";
        try
        {
            docA.SavePdf(pathA);
            docB.SavePdf(pathB);

            Assert.Equal("pdf-A", File.ReadAllText(pathA));
            Assert.Equal("pdf-B", File.ReadAllText(pathB));
        }
        finally
        {
            if (File.Exists(pathA)) File.Delete(pathA);
            if (File.Exists(pathB)) File.Delete(pathB);
        }
    }

    [Fact]
    public void Load_UsesTheConfiguredLoader()
    {
        var loader = new CountingLoader();
        using var source = new MemoryStream();

        var doc = WordDocument.Load(source, EngineOptions.Default with { DocxLoader = () => loader });

        Assert.Equal(1, loader.LoadCalls);
        Assert.Empty(doc.Elements);
    }

    [Fact]
    public void Redact_UsesTheDocumentsOwnRedactor()
    {
        var doc = WordDocument.Create(
            EngineOptions.Default with { Redactor = () => new ContainsRedactor() });
        doc.AddParagraph("the SECRET here");

        doc.Redact(x => x.Contains("SECRET"));

        Assert.Equal("", doc.Elements.OfType<WordParagraph>().Single().Text);
    }

    [Fact]
    public void Redact_TwoDocumentsWithDifferentRedactors_DoNotInterfere()
    {
        var exact = WordDocument.Create(
            EngineOptions.Default with { Redactor = () => new ExactMatchRedactor() });
        var contains = WordDocument.Create(
            EngineOptions.Default with { Redactor = () => new ContainsRedactor() });

        exact.AddParagraph("CONFIDENTIAL report");
        contains.AddParagraph("the SECRET here");

        // "CONFIDENTIAL report" is not an exact match for "CONFIDENTIAL", so the exact-match
        // document keeps its text; the contains-match document clears its own.
        exact.Redact(x => x == "CONFIDENTIAL");
        contains.Redact(x => x.Contains("SECRET"));

        Assert.Equal("CONFIDENTIAL report", exact.Elements.OfType<WordParagraph>().Single().Text);
        Assert.Equal("", contains.Elements.OfType<WordParagraph>().Single().Text);
    }

    [Fact]
    public void BatchMerge_ClonesCarryTheDocumentsOptions()
    {
        var template = WordDocument.Create(
            EngineOptions.Default with { Docx = () => new MarkerDocxSerializer("CLONE") });
        template.AddParagraph("hello");

        var outputDir = Path.Combine(Path.GetTempPath(), $"fdx-engine-{Guid.NewGuid():N}");
        try
        {
            template.Merge(new[] { "record" }, (_, _) => { }, outputDir, "docx");

            // CloneForMerge must hand the clone the same options, or the batch would silently
            // fall back to the default serializer and write real packages instead.
            Assert.Equal("CLONE", File.ReadAllText(Path.Combine(outputDir, "0.docx")));
        }
        finally
        {
            if (Directory.Exists(outputDir)) Directory.Delete(outputDir, recursive: true);
        }
    }

    [Fact]
    public void Create_WithoutOptions_UsesTheDefault()
    {
        var doc = WordDocument.Create();
        var path = Path.GetTempFileName() + ".docx";
        try
        {
            doc.AddParagraph("x").SaveAs(path);

            // A real package, not a marker: the default strategy is the Open XML writer.
            using var archive = System.IO.Compression.ZipFile.OpenRead(path);
            Assert.NotEmpty(archive.Entries);
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }
}