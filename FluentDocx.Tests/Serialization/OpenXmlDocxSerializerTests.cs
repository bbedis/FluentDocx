using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using FluentDocx.Serialization;

namespace FluentDocx.Tests.Serialization;

public class OpenXmlDocxSerializerTests
{
    private static byte[] Render(WordDocument doc)
    {
        var stream = new MemoryStream();
        new OpenXmlDocxSerializer().Serialize(doc, stream);
        return stream.ToArray();
    }

    [Fact]
    public void RoundTrip_PreservesParagraphAndHeading()
    {
        var bytes = Render(
            WordDocument.Create()
                .AddHeading("Titre", 1)
                .AddParagraph("Corps"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var paras = d.MainDocumentPart!.Document!.Body!.Elements().Where(e => e is Paragraph).ToList();

        Assert.Equal(2, paras.Count);
        Assert.Contains("Corps", paras[1].InnerText);
    }

    [Fact]
    public void RoundTrip_HeadingLevel_MapsToStyle()
    {
        var bytes = Render(WordDocument.Create().AddHeading("Titre", 2));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var style = Assert.Single(d.MainDocumentPart!.Document!.Body!.Elements()
            .OfType<Paragraph>())
            .ParagraphProperties!.ParagraphStyleId!.Val;

        // ParagraphStyleId.Val is a StringValue; Word recognizes the "Heading{level}" ids.
        Assert.Equal("Heading2", style!.Value);
    }

    [Fact]
    public void RoundTrip_SpecialCharacters_Exact()
    {
        const string s = "A & B <c> \"d\" {{X}} é 100% 😀";
        var bytes = Render(WordDocument.Create().AddParagraph(s));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var texts = d.MainDocumentPart!.Document!.Body!.Elements()
            .OfType<Paragraph>()
            .Select(p => p.InnerText);

        Assert.Contains(s, texts);
    }

    [Fact]
    public void RaggedRows_NormalizeToMaxColumns()
    {
        var bytes = Render(WordDocument.Create().AddTable(t => t.AddRow("a", "b", "c").AddRow("x")));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var table = Assert.Single(d.MainDocumentPart!.Document!.Body!.Elements().OfType<Table>());

        Assert.All(table.Elements().OfType<TableRow>(),
            r => Assert.Equal(3, r.Elements().OfType<TableCell>().Count()));
    }

    [Fact]
    public void EmptyCell_ProducesEmptyRun_NotCrash()
    {
        var bytes = Render(WordDocument.Create().AddTable(t => t.AddRow("", "ok")));

        Assert.NotEmpty(bytes);

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var table = Assert.Single(d.MainDocumentPart!.Document!.Body!.Elements().OfType<Table>());
        var firstRow = Assert.Single(table.Elements().OfType<TableRow>());
        // The row has two cells ("", "ok"); the empty one is first.
        var firstCell = firstRow.Elements().OfType<TableCell>().First();

        // The empty cell still yields a valid paragraph with an (empty) run.
        Assert.Single(firstCell.Elements().OfType<Paragraph>());
        Assert.Single(firstCell.Descendants<Run>());
    }

    [Fact]
    public void Serialize_NullDoc_Throws()
        => Assert.Throws<ArgumentNullException>(
            () => new OpenXmlDocxSerializer().Serialize(null!, new MemoryStream()));

    [Fact]
    public void Serialize_NullStream_Throws()
        => Assert.Throws<ArgumentNullException>(
            () => new OpenXmlDocxSerializer().Serialize(WordDocument.Create(), null!));

    // --- v2: headers / footers / fields / sections ---

    [Fact]
    public void RoundTrip_HeaderFooter_PartsPresent_WithConfiguredText()
    {
        var bytes = Render(
            WordDocument.Create()
                .AddParagraph("Corps")
                .Header(h => h.Text("Confidentiel"))
                .Footer(f => f.Text("Rapport 2026")));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var main = d.MainDocumentPart!;

        var header = Assert.Single(main.HeaderParts);
        Assert.Contains("Confidentiel", header.Header!.InnerText);
        var footer = Assert.Single(main.FooterParts);
        Assert.Contains("Rapport 2026", footer.Footer!.InnerText);
    }

    [Fact]
    public void RoundTrip_FooterFields_EmitPageAndNumPagesInstructions()
    {
        var bytes = Render(
            WordDocument.Create()
                .AddParagraph("Corps")
                .Footer(f => f.Text("Page ").PageNumber().Text(" / ").TotalPages()));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var footer = Assert.Single(d.MainDocumentPart!.FooterParts).Footer!;
        var instructions = footer.Descendants<DocumentFormat.OpenXml.Wordprocessing.FieldCode>()
            .Select(f => f.Text)
            .ToList();

        Assert.Contains(" PAGE ", instructions);
        Assert.Contains(" NUMPAGES ", instructions);
        // Canonical complex field: begin + separate + end per field.
        var begins = footer.Descendants<DocumentFormat.OpenXml.Wordprocessing.FieldChar>()
            .Count(f => (FieldCharValues)f.FieldCharType! == FieldCharValues.Begin);
        Assert.Equal(2, begins);
    }

    [Fact]
    public void RoundTrip_AddSection_ProducesNextPageSectionBreak()
    {
        var bytes = Render(
            WordDocument.Create()
                .AddParagraph("Première")
                .AddSection()
                .AddParagraph("Deuxième"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var sectPrs = d.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().ToList();

        Assert.Equal(2, sectPrs.Count);
        // The w:type element is a child of w:sectPr (not a generated property on it in 3.x),
        // so read it via Descendants.
        var nextPages = sectPrs
            .Select(s => s.Descendants<SectionType>().FirstOrDefault())
            .Where(t => t is { Val: not null } && t.Val.Value == SectionMarkValues.NextPage)
            .Count();
        Assert.Equal(1, nextPages);
    }

    [Fact]
    public void RoundTrip_Alignment_EmittedAsJustification()
    {
        var bytes = Render(
            WordDocument.Create()
                .AddParagraph("Corps")
                .Header(h => h.AlignCenter().Text("Centre"))
                .Footer(f => f.AlignRight().Text("Droite")));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var main = d.MainDocumentPart!;

        var headerPara = main.HeaderParts.Single().Header!.Descendants<Paragraph>().First();
        Assert.Equal(JustificationValues.Center,
            (JustificationValues)headerPara.ParagraphProperties!.Justification!.Val!);

        var footerPara = main.FooterParts.Single().Footer!.Descendants<Paragraph>().First();
        Assert.Equal(JustificationValues.Right,
            (JustificationValues)footerPara.ParagraphProperties!.Justification!.Val!);
    }

    [Fact]
    public void RoundTrip_LastHeaderFooterCallWins()
    {
        var bytes = Render(
            WordDocument.Create()
                .AddParagraph("Corps")
                .Footer(f => f.Text("premier"))
                .Footer(f => f.Text("second")));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var footers = d.MainDocumentPart!.FooterParts;
        Assert.Single(footers);
        Assert.Contains("second", footers.Single().Footer!.InnerText);
        Assert.DoesNotContain("premier", footers.Single().Footer!.InnerText);
    }

    [Fact]
    public void RoundTrip_NoHeaderFooter_NoParts()
    {
        var bytes = Render(WordDocument.Create().AddParagraph("Corps"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var main = d.MainDocumentPart!;
        Assert.Empty(main.HeaderParts);
        Assert.Empty(main.FooterParts);
    }

    [Fact]
    public void RoundTrip_NullTextSpan_EmptyRun_NoCrash()
    {
        var bytes = Render(
            WordDocument.Create()
                .Header(h => h.Text(null!))
                .Footer(f => f.Text(null!)));

        Assert.NotEmpty(bytes);
        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var main = d.MainDocumentPart!;
        Assert.Single(main.HeaderParts);
        Assert.Single(main.FooterParts);
    }

    [Fact]
    public void RoundTrip_LonePageNumberField_IsValid()
    {
        var bytes = Render(WordDocument.Create().Footer(f => f.PageNumber()));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var footer = Assert.Single(d.MainDocumentPart!.FooterParts).Footer!;
        var instructions = footer.Descendants<DocumentFormat.OpenXml.Wordprocessing.FieldCode>()
            .Select(f => f.Text)
            .ToList();
        Assert.Single(instructions);
        Assert.Equal(" PAGE ", instructions.Single());
    }

    // The spec requires the header/footer parts to be referenced from *every* w:sectPr —
    // both the intermediate section-break sectPr and the body's final sectPr — so the
    // header/footer repeats on every page/section. If only the final sectPr carried the
    // reference, the footer would be missing on the first page.
    [Fact]
    public void RoundTrip_HeaderFooter_ReferencedOnEverySection()
    {
        var bytes = Render(
            WordDocument.Create()
                .AddParagraph("Page 1")
                .Header(h => h.Text("Confidentiel"))
                .Footer(f => f.Text("Rapport"))
                .AddSection()
                .AddParagraph("Page 2"));

        using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
        var main = d.MainDocumentPart!;
        var sectPrs = main.Document!.Body!.Descendants<SectionProperties>().ToList();

        // The section break produces an intermediate sectPr; the body's final sectPr is the
        // last one. Two in total.
        Assert.Equal(2, sectPrs.Count);

        var headerId = main.GetIdOfPart(main.HeaderParts.Single());
        var footerId = main.GetIdOfPart(main.FooterParts.Single());

        // Both sectPrs point at the same shared parts via the same relationship ids.
        Assert.All(sectPrs,
            s =>
            {
                Assert.Single(s.Descendants<HeaderReference>(), r => r.Id!.Value == headerId);
                Assert.Single(s.Descendants<FooterReference>(), r => r.Id!.Value == footerId);
            });
    }
}
