using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Model;

/// <summary>
/// Tests for the asynchronous save methods.
/// </summary>
public class WordDocumentAsyncTests
{
    [Fact]
    public async Task SaveAsAsync_Docx_ProducesValidFile()
    {
        var path = Path.GetTempFileName() + ".docx";
        try
        {
            var doc = WordDocument.Create(path);
            doc.AddHeading("Title", 1).AddParagraph("Body text.");

            await doc.SaveAsAsync(path);

            Assert.True(File.Exists(path));
            var bytes = File.ReadAllBytes(path);
            Assert.NotEmpty(bytes);
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public async Task SaveAsAsync_Pdf_ProducesValidPdf()
    {
        var path = Path.GetTempFileName() + ".pdf";
        try
        {
            var doc = WordDocument.Create(path);
            doc.AddHeading("Title", 1).AddParagraph("Body text.");

            await doc.SaveAsAsync(path);

            Assert.True(File.Exists(path));
            var bytes = File.ReadAllBytes(path);
            // PDF magic number: %PDF
            Assert.Equal((byte)'%', bytes[0]);
            Assert.Equal((byte)'P', bytes[1]);
            Assert.Equal((byte)'D', bytes[2]);
            Assert.Equal((byte)'F', bytes[3]);
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public async Task SavePdfAsync_ProducesValidPdf()
    {
        var path = Path.GetTempFileName() + ".tmp";
        try
        {
            var doc = WordDocument.Create(path);
            doc.AddHeading("Title", 1).AddParagraph("Body text.");

            await doc.SavePdfAsync(path);

            Assert.True(File.Exists(path));
            var bytes = File.ReadAllBytes(path);
            Assert.Equal((byte)'%', bytes[0]);
            Assert.Equal((byte)'P', bytes[1]);
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public async Task SaveAsAsync_UnknownExtension_Throws()
    {
        var path = Path.GetTempFileName() + ".xyz";
        try
        {
            var doc = WordDocument.Create();
            await Assert.ThrowsAnyAsync<Exception>(async () => await doc.SaveAsAsync(path));
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public async Task SaveAsAsync_NullPath_Throws()
    {
        var doc = WordDocument.Create();
        await Assert.ThrowsAnyAsync<Exception>(async () => await doc.SaveAsAsync(null!));
    }

    [Fact]
    public async Task SavePdfAsync_NullPath_Throws()
    {
        var doc = WordDocument.Create();
        await Assert.ThrowsAnyAsync<Exception>(async () => await doc.SavePdfAsync(null!));
    }

    [Fact]
    public async Task SaveAsync_ProducesValidDocx()
    {
        var path = Path.GetTempFileName() + ".docx";
        try
        {
            var doc = WordDocument.Create(path)
                .AddHeading("Title", 1)
                .AddParagraph("Body text.");

            await doc.SaveAsync();

            Assert.True(File.Exists(path));
            var bytes = File.ReadAllBytes(path);
            Assert.NotEmpty(bytes);
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public async Task SaveAsync_NoStoredPath_Throws()
    {
        var doc = WordDocument.Create(); // no path stored
        await Assert.ThrowsAnyAsync<Exception>(async () => await doc.SaveAsync());
    }

    [Fact]
    public void SaveAsAsync_ReturnsTask_ForNonPrimitivePaths()
    {
        var path = Path.GetTempFileName() + ".docx";
        try
        {
            var doc = WordDocument.Create(path);
            doc.AddHeading("Title", 1);
            // Verify the method returns a Task (compilation check)
            var task = doc.SaveAsAsync(path);
            Assert.NotNull(task);
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }
}
