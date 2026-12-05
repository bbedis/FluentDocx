using FluentDocx.Model;

namespace FluentDocx.Tests.Model;

public class WordImageTests : IDisposable
{
    private readonly List<string> _tempFiles = [];

    private string TempFile(string extension)
    {
        var path = Path.Combine(Path.GetTempPath(), $"fd_img_{Guid.NewGuid():N}{extension}");
        File.WriteAllBytes(path, [0x89, 0x50, 0x4E, 0x47]); // minimal bytes; ctor only reads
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

    [Theory]
    [InlineData(".png", "png")]
    [InlineData(".jpg", "jpeg")]
    [InlineData(".jpeg", "jpeg")]
    [InlineData(".gif", "gif")]
    [InlineData(".bmp", "bmp")]
    [InlineData(".webp", "webp")]
    [InlineData(".tiff", "png")] // unknown extension falls back to png
    public void WordImage_PathCtor_InfersFormatFromExtension(string extension, string expected)
    {
        var image = new WordImage(TempFile(extension));
        Assert.Equal(expected, image.Format);
        Assert.NotEmpty(image.Data);
        Assert.Null(image.WidthPt);
        Assert.Null(image.HeightPt);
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