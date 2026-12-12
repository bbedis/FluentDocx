using System.IO.Compression;
using System.Text;
using FluentDocx.Model;

namespace FluentDocx.Tests.Operations;

/// <summary>
/// v7 — a Word-authored page break (<c>w:br w:type="page"</c>, Word's "Insert Page Break")
/// must survive a load → save round trip. The loader converts it to a paragraph's
/// <c>pageBreakBefore</c> (the shape the model and the composer honour); the re-save writes
/// it back. The input is a minimal raw-OPC <c>.docx</c> built here rather than through
/// FluentDocx, because FluentDocx's own save writes <c>w:pageBreakBefore</c> and never emits
/// the <c>w:br</c> run form — so a round trip of FluentDocx output could not exercise the
/// read path this guards.
/// </summary>
public sealed class PageBreakRoundTripTests : IDisposable
{
    private readonly string _dir =
        Path.Combine(Path.GetTempPath(), "fluentdocx-pagebreak-" + Guid.NewGuid().ToString("N"));

    public void Dispose()
    {
        if (Directory.Exists(_dir))
            Directory.Delete(_dir, recursive: true);
    }

    [Fact]
    public void Load_converts_a_word_page_break_run_to_page_break_before()
    {
        var path = WriteWordPageBreakDocx();

        using var doc = WordDocument.Load(path);

        Assert.Contains(doc.Elements.OfType<WordParagraph>(), p => p.PageBreakBefore);
    }

    [Fact]
    public void A_word_page_break_survives_a_full_round_trip()
    {
        var path = WriteWordPageBreakDocx();
        var outPath = Path.Combine(_dir, "round-trip.docx");

        using (var doc = WordDocument.Load(path))
            doc.SaveAs(outPath);

        using var reloaded = WordDocument.Load(outPath);
        Assert.Contains(reloaded.Elements.OfType<WordParagraph>(), p => p.PageBreakBefore);
    }

    [Fact]
    public void The_text_around_a_word_page_break_is_preserved()
    {
        var path = WriteWordPageBreakDocx();

        using var doc = WordDocument.Load(path);

        var text = string.Concat(doc.Elements.OfType<WordParagraph>().Select(p => p.FullText));
        Assert.Contains("Before the break.", text);
        Assert.Contains("After the break.", text);
    }

    /// <summary>Writes a minimal Word-style <c>.docx</c>: "Before the break.", a lone
    /// page-break run, "After the break." — the exact shape Word produces for an inserted
    /// page break.</summary>
    private string WriteWordPageBreakDocx()
    {
        Directory.CreateDirectory(_dir);
        var path = Path.Combine(_dir, "page-break.docx");
        using var zip = ZipFile.Open(path, ZipArchiveMode.Create);
        Add(zip, "[Content_Types].xml", ContentTypes);
        Add(zip, "_rels/.rels", Relationships);
        Add(zip, "word/document.xml", Document);
        return path;
    }

    private static void Add(ZipArchive zip, string name, string content)
    {
        var entry = zip.CreateEntry(name);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, new UTF8Encoding(false));
        writer.Write(content);
    }

    private const string ContentTypes =
        """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>
        """;

    private const string Relationships =
        """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>
        """;

    private const string Document =
        """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Before the break.</w:t></w:r></w:p><w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p><w:r><w:t>After the break.</w:t></w:r></w:p></w:body></w:document>
        """;
}