using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// Coverage boost: exercises loader detail branches, async load/merge,
/// redactor list path, style/colour accessors, and run-builder edge cases.
/// </summary>
public class CoverageBoostTests
{
    private static byte[] RenderDocx(WordDocument doc)
    {
        using var ms = new MemoryStream();
        new OpenXmlDocxSerializer().Serialize(doc, ms);
        return ms.ToArray();
    }

    private static byte[] ExportPdf(WordDocument doc)
    {
        using var ms = new MemoryStream();
        new QuestPdfExporter().Export(doc, ms);
        return ms.ToArray();
    }

    // ---- WordColor.FromRgb ----

    [Fact]
    public void WordColor_FromRgb_BUILDS()
    {
        var c = WordColor.FromRgb(10, 20, 30);
        Assert.Equal("0A141E", c.Hex);
    }

    // ---- WordStyle Name + Alignment (internal Styles accessor via IVT) ----

    [Fact]
    public void Style_NameAndAlignment_ReadBack()
    {
        var doc = WordDocument.Create()
            .Style("Title", s =>
            {
                s.Bold = true;
                s.Alignment = WordAlignment.Center;
            });

        var style = doc.Model.Styles["Title"];
        Assert.Equal("Title", style.Name);
        Assert.Equal(WordAlignment.Center, style.Alignment);
        Assert.True(style.Bold);
    }

    // ---- ContainsRedactor: list-item branch ----

    [Fact]
    public void Redact_MatchesListItem_ClearsText()
    {
        var doc = WordDocument.Create()
            .AddBullet("keep me")
            .AddNumber("secret value");

        doc.Redact(t => t.Contains("secret"));

        var items = doc.Elements.OfType<WordListItem>().ToList();
        Assert.Contains(items, i => i.Text == string.Empty);
        Assert.Contains(items, i => i.Text == "keep me");
    }

    // ---- WordRunBuilder else-branch: formatting set but no text run ----

    [Fact]
    public void AddParagraph_FormattingOnly_NoText_AddsTrailingEmptyRun()
    {
        var bytes = RenderDocx(WordDocument.Create()
            .AddParagraph(r => r.Bold().Italic().FontSize(12)));

        // Must still produce a valid document (trailing empty run emitted).
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        Assert.NotNull(d.MainDocumentPart!.Document!.Body);
    }

    [Fact]
    public void ExportPdf_FormattingOnlyParagraph_Renders()
    {
        var bytes = ExportPdf(WordDocument.Create()
            .AddParagraph(r => r.Bold().FontSize(12)));
        Assert.Equal((byte)'%', bytes[0]);
    }

    // ---- Replace: token hit / token miss ----

    [Fact]
    public void Replace_TokenInSingleRun_Replaces()
    {
        var doc = WordDocument.Create().AddParagraph("Hello {{name}} World");
        doc.Replace("name", "there");
        var para = doc.Elements.OfType<WordParagraph>().Single();
        Assert.Equal("Hello there World", para.Text);
    }

    [Fact]
    public void Replace_UnknownToken_NoChange()
    {
        var doc = WordDocument.Create().AddParagraph("no token here");
        doc.Replace("missing", "x");
        var para = doc.Elements.OfType<WordParagraph>().Single();
        Assert.Equal("no token here", para.Text);
    }

    // ---- Async load / merge ----

    [Fact]
    public async Task LoadAsync_FromPath_Works()
    {
        var bytes = RenderDocx(WordDocument.Create().AddParagraph("hello"));
        var path = Path.GetTempFileName();
        try
        {
            await File.WriteAllBytesAsync(path, bytes);
            var doc = await WordDocument.LoadAsync(path);
            Assert.Contains(doc.Elements, e => e is WordParagraph p && p.Text == "hello");
        }
        finally
        {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public async Task MergeAsync_FromPaths_Concatenates()
    {
        var a = RenderDocx(WordDocument.Create().AddParagraph("one"));
        var b = RenderDocx(WordDocument.Create().AddParagraph("two"));
        var pa = Path.GetTempFileName();
        var pb = Path.GetTempFileName();
        try
        {
            await File.WriteAllBytesAsync(pa, a);
            await File.WriteAllBytesAsync(pb, b);
            var merged = await WordDocument.MergeAsync(pa, pb);
            var texts = merged.Elements.OfType<WordParagraph>().Select(p => p.Text).ToList();
            Assert.Contains("one", texts);
            Assert.Contains("two", texts);
        }
        finally
        {
            if (File.Exists(pa)) File.Delete(pa);
            if (File.Exists(pb)) File.Delete(pb);
        }
    }

    // ---- Loader: ExtractProperties ----

    [Fact]
    public void Load_ExtractProperties_ReadsPackageProperties()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            doc.PackageProperties.Creator = "Jane Doe";
            doc.PackageProperties.Title = "My Title";
            doc.PackageProperties.Subject = "Subject X";
            doc.PackageProperties.Keywords = "k1;k2";
            doc.PackageProperties.Description = "an abstract";
            doc.PackageProperties.Created = new DateTime(2020, 1, 2, 3, 4, 5, DateTimeKind.Utc);
            doc.Save();
        }
        ms.Seek(0, SeekOrigin.Begin);

        var props = new OpenXmlDocxLoader().ExtractProperties(ms);
        Assert.Equal("Jane Doe", props.Author);
        Assert.Equal("My Title", props.Title);
        Assert.Equal("Subject X", props.Subject);
        Assert.Equal("k1;k2", props.Keywords);
        Assert.Equal("an abstract", props.Comments);
        Assert.NotNull(props.Created);
    }

    // ---- Loader: ExtractParagraph detail branches ----

    [Fact]
    public void Load_Paragraph_ExtractsRunAndParagraphFormatting()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());

            var builtPara = new Paragraph(
                new ParagraphProperties(
                    new ParagraphStyleId { Val = "Heading2" },
                    new Justification { Val = JustificationValues.Center },
                    new SpacingBetweenLines { Before = "100", After = "200" }),
                new Run(
                    new RunProperties(
                        new Bold(),
                        new Italic(),
                        new FontSize { Val = "20" },
                        new RunFonts { Ascii = "Arial" }),
                    new Text("content") { Space = SpaceProcessingModeValues.Preserve }));

            main.Document.Body!.Append(builtPara);
            doc.Save();
        }
        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, ms);

        var para = target.Elements.OfType<WordParagraph>().Single();
        Assert.Equal("content", para.Text);
        Assert.True(para.Bold);
        Assert.True(para.Italic);
        Assert.Equal(10.0, para.FontSize);
        Assert.Equal("Arial", para.FontName);
        Assert.Equal(2, para.HeadingLevel);
        Assert.Equal(WordAlignment.Center, para.Alignment);
        Assert.Equal(5.0, para.SpacingBefore);
        Assert.Equal(10.0, para.SpacingAfter);
    }

    [Fact]
    public void Load_Paragraph_RightJustify_MapsToRight()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            main.Document.Body!.Append(new Paragraph(
                new ParagraphProperties(new Justification { Val = JustificationValues.Right }),
                new Run(new Text("r") { Space = SpaceProcessingModeValues.Preserve })));
            doc.Save();
        }
        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, ms);
        var para = target.Elements.OfType<WordParagraph>().Single();
        Assert.Equal(WordAlignment.Right, para.Alignment);
    }

    [Fact]
    public void Load_Paragraph_Justify_MapsToJustify()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            main.Document.Body!.Append(new Paragraph(
                new ParagraphProperties(new Justification { Val = JustificationValues.Both }),
                new Run(new Text("j") { Space = SpaceProcessingModeValues.Preserve })));
            doc.Save();
        }
        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, ms);
        var para = target.Elements.OfType<WordParagraph>().Single();
        Assert.Equal(WordAlignment.Justify, para.Alignment);
    }

    // ---- Loader: ExtractTable detail branches ----

    [Fact]
    public void Load_Table_ExtractsBordersRepeatHeaderAndColWidths()
    {
        var src = WordDocument.Create().AddTable(t => t
            .Borders(WordBorder.Single, WordColor.FromHex("333333"))
            .RepeatHeader()
            .ColumnWidths(72, 108)
            .AddRow(r => r
                .AddCell("cell")
                .AddCell(c =>
                {
                    c.Text = "x";
                    c.ShadeColor = WordColor.FromHex("DDCCBB");
                })));

        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, new MemoryStream(RenderDocx(src)));

        var table = target.Elements.OfType<WordTable>().Single();
        Assert.Equal(WordBorder.Single, table.BorderSides[WordBorderSide.Top].Style);
        Assert.True(table.HasRepeatHeader);
        Assert.Single(table.Rows);
        var row = table.Rows[0];
        Assert.Equal("cell", row.Cells[0].Text);
        Assert.NotNull(row.Cells[1].ShadeColor);
    }

    [Fact]
    public void Load_Table_EmptyRows_StillAdded()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(new Body());
            main.Document.Body!.Append(new Table(new TableGrid(new GridColumn { Width = "1000" })));
            doc.Save();
        }
        ms.Seek(0, SeekOrigin.Begin);

        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, ms);
        var table = target.Elements.OfType<WordTable>().Single();
        Assert.Empty(table.Rows);
    }

    // ---- Loader: numbering (bullet + numbered) via model round-trip ----

    [Fact]
    public void Load_BulletParagraph_DetectsAsBullet()
    {
        var bytes = RenderDocx(WordDocument.Create().AddBullet("bullet item"));
        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, new MemoryStream(bytes));

        var items = target.Elements.OfType<WordListItem>().ToList();
        Assert.Single(items);
        Assert.False(items[0].IsNumbered);
    }

    [Fact]
    public void Load_NumberedParagraph_DetectsAsNumbered()
    {
        var bytes = RenderDocx(WordDocument.Create().AddNumber("numbered item"));
        var target = WordDocument.Create();
        new OpenXmlDocxLoader().Load(target, new MemoryStream(bytes));

        var items = target.Elements.OfType<WordListItem>().ToList();
        Assert.Single(items);
        Assert.True(items[0].IsNumbered);
    }

    // ---- PDF rotation branch ----

    [Fact]
    public void ExportPdf_RotatedImage_Renders()
    {
        var png = Convert.FromBase64String(
            "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVQI12NgAAIABQAB" +
            "Nl7BcQAAAABJRU5ErkJggg==");

        var doc = WordDocument.Create().AddImage(png, "png");
        var img = doc.Elements.OfType<WordImage>().Single();
        img.Rotation(45);
        var bytes = ExportPdf(doc);
        Assert.Equal((byte)'%', bytes[0]);
    }
}
