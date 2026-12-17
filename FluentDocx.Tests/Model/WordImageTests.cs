using FluentDocx.Model;

namespace FluentDocx.Tests.Model;

public class WordImageTests : IDisposable
{
    private readonly List<string> _tempFiles = [];

    private string TempFile(string extension, byte[]? bytes = null)
    {
        var path = Path.Combine(Path.GetTempPath(), $"fd_img_{Guid.NewGuid():N}{extension}");
        File.WriteAllBytes(path, bytes ?? [0x89, 0x50, 0x4E, 0x47]); // PNG signature; ctor only reads
        _tempFiles.Add(path);
        return path;
    }

    public void Dispose()
    {
        foreach (var path in _tempFiles)
        {
            try { File.Delete(path); } catch (IOException) { /* best effort */ }
        }
    }

    public static TheoryData<string, string, byte[]> SignatureCases() => new()
    {
        { ".png", "png", new byte[] { 0x89, 0x50, 0x4E, 0x47 } },
        { ".jpg", "jpeg", new byte[] { 0xFF, 0xD8, 0xFF, 0xE0 } },
        { ".jpeg", "jpeg", new byte[] { 0xFF, 0xD8, 0xFF, 0xE0 } },
        { ".gif", "gif", new byte[] { 0x47, 0x49, 0x46, 0x38, 0x39, 0x61 } },
        { ".bmp", "bmp", new byte[] { 0x42, 0x4D, 0x00, 0x00 } },
        { ".webp", "webp", new byte[] { 0x52, 0x49, 0x46, 0x46, 0x1A, 0x00, 0x00, 0x00, 0x57, 0x45, 0x42, 0x50 } },
        // The bytes are a PNG signature — the format is the bytes', not the extension's.
        { ".tiff", "png", new byte[] { 0x89, 0x50, 0x4E, 0x47 } },
    };

    [Theory]
    [MemberData(nameof(SignatureCases))]
    public void WordImage_PathCtor_ReadsFormatFromSignature(string extension, string expected, byte[] bytes)
    {
        var image = new WordImage(TempFile(extension, bytes));
        Assert.Equal(expected, image.Format);
        Assert.NotEmpty(image.Data);
        Assert.Null(image.WidthPt);
        Assert.Null(image.HeightPt);
    }

    [Fact]
    public void WordImage_PathCtor_ExtensionThatLies_LosesToTheSignature()
    {
        // A .png file whose bytes are a JPEG: the picture is a JPEG.
        var image = new WordImage(TempFile(".png", [0xFF, 0xD8, 0xFF, 0xE0]));
        Assert.Equal("jpeg", image.Format);
    }

    [Fact]
    public void WordImage_PathCtor_UnknownBytes_ThrowsArgumentException()
    {
        var path = TempFile(".xyz", [0x00, 0x01, 0x02, 0x03]);
        Assert.Throws<ArgumentException>(() => new WordImage(path));
    }

    [Fact]
    public void WordImage_PathCtor_NullPath_Throws()
        => Assert.Throws<ArgumentNullException>(() => new WordImage((string)null!));

    [Fact]
    public void WordImage_PathSizeCtor_SetsUniformDimensions()
    {
        var image = new WordImage(TempFile(".png"), 120);
        Assert.Equal(120, image.WidthPt);
        Assert.Equal(120, image.HeightPt);
    }

    [Fact]
    public void WordImage_Rotation_SetsAngleAndReturnsSelf()
    {
        var image = new WordImage([0x01], "png");
        var returned = image.Rotation(90);
        Assert.Same(image, returned);
        Assert.Equal(90, image.RotationDeg);
    }
}