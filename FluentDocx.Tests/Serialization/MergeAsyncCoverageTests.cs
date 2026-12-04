using FluentDocx.Model;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// Targets MergeAsync&lt;T&gt; state machine (WordDocument.cs lines 625-651).
/// </summary>
public class MergeAsyncCoverageTests
{
    private record Person(string Name, int Age);

    [Fact]
    public async Task MergeAsync_ProducesMultipleDocxFiles()
    {
        var records = new[]
        {
            new Person("Alice", 30),
            new Person("Bob", 25),
        };

        using var template = WordDocument.Create();
        template.AddParagraph("Name: {{Name}}");
        template.AddParagraph("Age: {{Age}}");

        var tempDir = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString());
        try
        {
            await template.MergeAsync(records, async (rec, doc) =>
            {
                doc.Replace("Name", rec.Name);
                doc.Replace("Age", rec.Age.ToString());
            }, tempDir, "docx");

            var files = Directory.GetFiles(tempDir, "*.docx").OrderBy(f => f).ToList();
            Assert.Equal(2, files.Count);

            // Verify first file content.
            var loaded1 = WordDocument.Load(files[0]);
            var paras1 = loaded1.Elements.OfType<WordParagraph>().ToList();
            Assert.Equal("Name: Alice", paras1[0].Text);
            Assert.Equal("Age: 30", paras1[1].Text);

            // Verify second file content.
            var loaded2 = WordDocument.Load(files[1]);
            var paras2 = loaded2.Elements.OfType<WordParagraph>().ToList();
            Assert.Equal("Name: Bob", paras2[0].Text);
            Assert.Equal("Age: 25", paras2[1].Text);
        }
        finally
        {
            if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true);
        }
    }

    [Fact]
    public async Task MergeAsync_WithPdfExtension_ProducesPdfFiles()
    {
        var records = new[] { new Person("X", 1) };

        using var template = WordDocument.Create();
        template.AddParagraph("{{Name}}");

        var tempDir = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString());
        try
        {
            await template.MergeAsync(records, (Func<Person, WordDocument, Task>)(async (rec, doc) =>
                doc.Replace("Name", rec.Name)), tempDir, "pdf");

            var files = Directory.GetFiles(tempDir, "*.pdf").ToList();
            Assert.Single(files);
            Assert.Equal((byte)'%', File.ReadAllBytes(files[0])[0]);
        }
        finally
        {
            if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true);
        }
    }

    [Fact]
    public async Task MergeAsync_EmptyRecords_Succeeds()
    {
        var records = Array.Empty<Person>();

        using var template = WordDocument.Create();
        template.AddParagraph("Hello");

        var tempDir = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString());
        try
        {
            await template.MergeAsync(records, async (rec, doc) => { }, tempDir, "docx");
            Assert.Empty(Directory.GetFiles(tempDir));
        }
        finally
        {
            if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true);
        }
    }

    [Fact]
    public async Task MergeAsync_NullRecords_ThrowsArgumentNullException()
    {
        using var template = WordDocument.Create();
        await Assert.ThrowsAnyAsync<ArgumentNullException>(async () =>
            await template.MergeAsync(null!, (Func<Person, WordDocument, Task>)(async (rec, doc) => { }), "/tmp", "docx"));
    }

    [Fact]
    public async Task MergeAsync_NullFillFunc_ThrowsArgumentNullException()
    {
        var records = new[] { new Person("A", 1) };
        using var template = WordDocument.Create();

        await Assert.ThrowsAnyAsync<ArgumentNullException>(async () =>
            await template.MergeAsync(records, (Func<Person, WordDocument, Task>)null!, "/tmp", "docx"));
    }

    [Fact]
    public async Task MergeAsync_NullOutputPath_Throws()
    {
        using var template = WordDocument.Create();
        await Assert.ThrowsAnyAsync<ArgumentNullException>(async () =>
            await template.MergeAsync(Array.Empty<Person>(), async (rec, doc) => { }, null!, "docx"));
    }

    [Fact]
    public async Task MergeAsync_InvalidExtension_Throws()
    {
        var records = new[] { new Person("A", 1) };
        using var template = WordDocument.Create();

        await Assert.ThrowsAnyAsync<ArgumentException>(async () =>
            await template.MergeAsync(records, async (rec, doc) => { }, "/tmp", "txt"));
    }
}
