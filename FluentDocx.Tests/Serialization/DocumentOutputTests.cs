using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Covers <see cref="DocumentOutput"/> — the class that decides which writer a path selects.
/// The rule used to live inside <see cref="WordDocument"/>, so it could only be reached
/// through the fluent surface; it is now its own seam and is tested as one.
/// </summary>
public class DocumentOutputTests
{
    #region Fakes

    /// <summary>Writes a fixed marker, so a test can prove which strategy actually ran.</summary>
    private sealed class MarkerDocxSerializer(string marker) : IDocxSerializer
    {
        public void Serialize(WordDocument doc, Stream target)
        {
            ArgumentNullException.ThrowIfNull(doc);
            ArgumentNullException.ThrowIfNull(target);
            using var writer = new StreamWriter(target);
            writer.Write(marker);
        }
    }

    private sealed class MarkerPdfExporter(string marker) : IPdfExporter
    {
        public void Export(WordDocument doc, Stream target)
        {
            ArgumentNullException.ThrowIfNull(doc);
            ArgumentNullException.ThrowIfNull(target);
            using var writer = new StreamWriter(target);
            writer.Write(marker);
        }
    }

    #endregion

    private static string TempPath(string extension) =>
        Path.Combine(Path.GetTempPath(), $"fdx-output-{Guid.NewGuid():N}{extension}");

    [Fact]
    public void NullOptions_Throws()
    {
        Assert.Throws<ArgumentNullException>(() => new DocumentOutput(null!));
    }

    [Fact]
    public void SaveAs_DocxExtension_RoutesToTheDocxSerializer()
    {
        var path = TempPath(".docx");
        var options = EngineOptions.Default with { Docx = () => new MarkerDocxSerializer("docx-marker") };
        try
        {
            using var doc = WordDocument.Create(options);

            new DocumentOutput(options).SaveAs(doc, path);

            Assert.Equal("docx-marker", File.ReadAllText(path));
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void SaveAs_PdfExtension_RoutesToThePdfExporter()
    {
        var path = TempPath(".pdf");
        var options = EngineOptions.Default with { Pdf = () => new MarkerPdfExporter("pdf-marker") };
        try
        {
            using var doc = WordDocument.Create(options);

            new DocumentOutput(options).SaveAs(doc, path);

            Assert.Equal("pdf-marker", File.ReadAllText(path));
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void SaveAs_UnknownExtension_Throws()
    {
        var path = TempPath(".xyz");
        try
        {
            using var doc = WordDocument.Create();

            var ex = Assert.Throws<ArgumentException>(
                () => new DocumentOutput(EngineOptions.Default).SaveAs(doc, path));
            Assert.Equal("path", ex.ParamName);
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void SaveAs_NullDocument_Throws()
    {
        var output = new DocumentOutput(EngineOptions.Default);

        Assert.Throws<ArgumentNullException>(() => output.SaveAs(null!, TempPath(".docx")));
    }

    [Fact]
    public void SaveAs_NullPath_Throws()
    {
        var output = new DocumentOutput(EngineOptions.Default);
        using var doc = WordDocument.Create();

        Assert.Throws<ArgumentNullException>(() => output.SaveAs(doc, null!));
    }

    [Fact]
    public void Save_WithoutAStoredPath_Throws()
    {
        using var doc = WordDocument.Create();
        var output = new DocumentOutput(EngineOptions.Default);

        var ex = Assert.Throws<InvalidOperationException>(() => output.Save(doc));
        Assert.Contains("SaveAs(path)", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void Save_UsesTheStoredPath()
    {
        var path = TempPath(".docx");
        var options = EngineOptions.Default with { Docx = () => new MarkerDocxSerializer("stored") };
        try
        {
            using var doc = WordDocument.Create(path, options);

            new DocumentOutput(options).Save(doc);

            Assert.Equal("stored", File.ReadAllText(path));
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void SavePdf_ForcesPdf_RegardlessOfExtension()
    {
        // The point of SavePdf is that the extension is ignored.
        var path = TempPath(".docx");
        var options = EngineOptions.Default with { Pdf = () => new MarkerPdfExporter("forced") };
        try
        {
            using var doc = WordDocument.Create(options);

            new DocumentOutput(options).SavePdf(doc, path);

            Assert.Equal("forced", File.ReadAllText(path));
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public async Task SaveAsAsync_RoutesByExtension()
    {
        var path = TempPath(".pdf");
        var options = EngineOptions.Default with { Pdf = () => new MarkerPdfExporter("async-pdf") };
        try
        {
            using var doc = WordDocument.Create(options);

            await new DocumentOutput(options).SaveAsAsync(doc, path);

            Assert.Equal("async-pdf", File.ReadAllText(path));
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public async Task SaveAsAsync_UnknownExtension_Throws()
    {
        var path = TempPath(".xyz");
        try
        {
            using var doc = WordDocument.Create();

            await Assert.ThrowsAsync<ArgumentException>(
                () => new DocumentOutput(EngineOptions.Default).SaveAsAsync(doc, path));
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public async Task SaveAsync_WithoutAStoredPath_Throws()
    {
        using var doc = WordDocument.Create();
        var output = new DocumentOutput(EngineOptions.Default);

        var ex = await Assert.ThrowsAsync<InvalidOperationException>(
            () => output.SaveAsync(doc));
        Assert.Contains("SaveAsAsync(path)", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public async Task SavePdfAsync_WritesPdf()
    {
        var path = TempPath(".pdf");
        var options = EngineOptions.Default with { Pdf = () => new MarkerPdfExporter("async-forced") };
        try
        {
            using var doc = WordDocument.Create(options);

            await new DocumentOutput(options).SavePdfAsync(doc, path);

            Assert.Equal("async-forced", File.ReadAllText(path));
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }
}