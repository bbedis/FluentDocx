using System.IO;
using DocumentFormat.OpenXml.Packaging;
using FluentDocx.Model;

namespace FluentDocx.Tests.Serialization;

public class PersistenceTests : IDisposable
{
    private readonly string _root =
        Path.Combine(Path.GetTempPath(), "fluentdocx", Guid.NewGuid().ToString("N"));

    private readonly List<string> _created = new();

    public PersistenceTests()
    {
        // File.Create does not create parent directories; stand up the per-test temp dir.
        Directory.CreateDirectory(_root);
    }

    private string Tmp(string extension)
    {
        var path = Path.Combine(_root, Guid.NewGuid().ToString("N") + extension);
        _created.Add(path);
        return path;
    }

    private static void AssertPdfHeader(byte[] bytes)
    {
        Assert.True(bytes.Length >= 4, "PDF output should be non-empty");
        var header = new[] { (byte)'%', (byte)'P', (byte)'D', (byte)'F' };
        Assert.True(bytes.AsSpan(0, 4).SequenceEqual(header),
            "PDF output must start with the %PDF magic number.");
    }

    public void Dispose()
    {
        foreach (var path in _created)
        {
            try
            {
                if (File.Exists(path))
                {
                    File.Delete(path);
                }
            }
            catch (IOException)
            {
                // Best-effort cleanup in tests.
            }
        }

        try
        {
            if (Directory.Exists(_root))
            {
                Directory.Delete(_root, recursive: true);
            }
        }
        catch (IOException)
        {
        }

        GC.SuppressFinalize(this);
    }

    [Fact]
    public void SaveAs_DocxExtension_ProducesReopenableDocx()
    {
        var path = Tmp(".docx");
        WordDocument.Create().AddParagraph("hi").SaveAs(path);

        Assert.True(File.Exists(path));
        Assert.True(new FileInfo(path).Length > 0);

        // The produced .docx must be a valid, re-openable package.
        using var stream = File.OpenRead(path);
        using var doc = WordprocessingDocument.Open(stream, false);
        var texts = doc.MainDocumentPart!.Document!.Body!.Elements()
            .Select(e => e.InnerText).Where(s => !string.IsNullOrEmpty(s));
        Assert.Contains("hi", texts);
    }

    [Fact]
    public void SaveAs_PdfExtension_ProducesPdf()
    {
        var path = Tmp(".pdf");
        WordDocument.Create().AddParagraph("hi").SaveAs(path);

        Assert.True(File.Exists(path));
        var bytes = File.ReadAllBytes(path);
        Assert.True(bytes.Length > 0);
        AssertPdfHeader(bytes);
    }

    [Fact]
    public void SaveAs_UppercaseExtension_RoutesByCaseInsensitively()
    {
        var docx = Tmp(".DOCX");
        var pdf = Tmp(".PDF");

        WordDocument.Create().AddParagraph("hi").SaveAs(docx);
        WordDocument.Create().AddParagraph("hi").SaveAs(pdf);

        Assert.True(new FileInfo(docx).Length > 0);
        AssertPdfHeader(File.ReadAllBytes(pdf));
    }

    [Fact]
    public void SavePdf_ForcesPdf_RegardlessOfExtension()
    {
        // SavePdf ignores the extension and always produces a PDF.
        var path = Tmp(".docx");
        WordDocument.Create().AddParagraph("hi").SavePdf(path);

        AssertPdfHeader(File.ReadAllBytes(path));
    }

    [Fact]
    public void Save_UsesStoredPathFromCreate()
    {
        var path = Tmp(".docx");
        WordDocument.Create(path).AddParagraph("hi").Save();

        Assert.True(new FileInfo(path).Length > 0);
    }

    [Fact]
    public void Save_NoStoredPath_Throws()
        => Assert.Throws<InvalidOperationException>(
            () => WordDocument.Create().AddParagraph("x").Save());

    [Theory]
    [InlineData("out.txt")]
    [InlineData("out")]
    [InlineData("C:\\dir\\report")]
    public void SaveAs_UnknownExtension_Throws(string p)
        => Assert.Throws<ArgumentException>(
            () => WordDocument.Create().AddParagraph("x").SaveAs(p));

    [Fact]
    public void SaveAs_NullPath_Throws()
        => Assert.Throws<ArgumentNullException>(() => WordDocument.Create().SaveAs(null!));

    [Fact]
    public void SavePdf_NullPath_Throws()
        => Assert.Throws<ArgumentNullException>(() => WordDocument.Create().SavePdf(null!));
}
