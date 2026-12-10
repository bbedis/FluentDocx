using System.Text.RegularExpressions;
using FluentDocx.Model;
using UglyToad.PdfPig;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// Fidelity harness for a real-world document: the CV that lives in
/// <c>FluentDocx.Tests/Assets/</c> is loaded with the Open XML loader, exported to PDF with
/// the Skia engine, and read back with PdfPig. The assertions answer the question Phase G
/// exists for — is the PDF closer or identical to the DOCX? Every text line the model holds
/// must appear in the PDF, and the page geometry must survive the export.
/// </summary>
public sealed class CvFidelityTests
{
    private const string AssetFileName = "BADIS_Bacem_CV_chauffeur_navette_python.docx";

    private static string AssetPath
    {
        get
        {
            var path = Path.Combine(AppContext.BaseDirectory, "Assets", AssetFileName);
            Assert.True(File.Exists(path), $"CV asset missing from test output: {path}");
            return path;
        }
    }

    /// <summary>
    /// Where the exported PDF lands so a human can open it: <c>samples-output/</c> at the
    /// repo root, found by walking up from the test binary. Falls back to the temp
    /// directory when the repo layout is not discoverable.
    /// </summary>
    private static string OutputDir
    {
        get
        {
            var dir = new DirectoryInfo(AppContext.BaseDirectory);
            while (dir is not null && !File.Exists(Path.Combine(dir.FullName, "FluentDocx.slnx")))
                dir = dir.Parent;
            var root = dir?.FullName ?? Path.GetTempPath();
            var outDir = Path.Combine(root, "samples-output");
            Directory.CreateDirectory(outDir);
            return outDir;
        }
    }

    private static string ExportPdf(WordDocument doc)
    {
        var pdfPath = Path.Combine(OutputDir,
            Path.GetFileNameWithoutExtension(AssetFileName) + ".pdf");
        doc.SavePdf(pdfPath);
        return pdfPath;
    }

    // Whitespace is stripped entirely, not collapsed: PdfPig joins wrapped lines with no
    // separator at all ("Paribas,Edenred", "laponctualité"), so a space that exists in
    // the model may simply be absent from the PDF at a wrap point. Stripping whitespace
    // from both sides compares the characters that carry the content, and still fails
    // loudly when a line is genuinely missing.
    private static string Squash(string text) =>
        Regex.Replace(text, @"\s+", "");

    /// <summary>Every non-empty text line the loaded model holds, in document order.</summary>
    private static List<string> ModelLines(WordDocument doc)
    {
        var lines = new List<string>();

        void FromElement(WordElement element)
        {
            switch (element)
            {
                case WordParagraph paragraph when !string.IsNullOrWhiteSpace(paragraph.FullText):
                    lines.Add(paragraph.FullText);
                    break;
                case WordListItem item when !string.IsNullOrWhiteSpace(item.Text):
                    lines.Add(item.Text);
                    break;
                case WordHyperlink link when !string.IsNullOrWhiteSpace(link.Text):
                    lines.Add(link.Text);
                    break;
                case WordTable table:
                    foreach (var row in table.Rows)
                        foreach (var cell in row.Cells)
                            if (!string.IsNullOrWhiteSpace(cell.Text))
                                lines.Add(cell.Text);
                    break;
            }
        }

        foreach (var element in doc.Elements)
            FromElement(element);

        return lines;
    }

    [Fact]
    public void Docx_into_the_pdf()
    {
        using var doc = WordDocument.Load("/Users/bacembadis/Downloads/BADIS_Bacem_CV_2025-2.docx");
        doc.SavePdf("/Users/bacembadis/Downloads/BADIS_Bacem_CV_2025-2.pdf");
        
        Assert.True(File.Exists("/Users/bacembadis/Downloads/BADIS_Bacem_CV_2025-2.pdf"), "PDF was not written.");
    }

    [Fact]
    public void Docx_into_the_docx()
    {
        using var doc = WordDocument.Load("/Users/bacembadis/Downloads/BADIS_Bacem_CV_2025-2.docx");
        doc.SaveAs("/Users/bacembadis/Downloads/BADIS_Bacem_CV_2025-3.docx");
        
        Assert.True(File.Exists("/Users/bacembadis/Downloads/BADIS_Bacem_CV_2025-2.pdf"), "PDF was not written.");
    }

    [Fact]
    public void The_cv_exports_to_a_pdf_that_opens()
    {
        using var doc = WordDocument.Load(AssetPath);

        var pdfPath = ExportPdf(doc);

        Assert.True(File.Exists(pdfPath), $"PDF was not written: {pdfPath}");
        Assert.StartsWith("%PDF", File.ReadAllText(pdfPath)[..4]);

        using var pdf = PdfDocument.Open(pdfPath);
        Assert.True(pdf.NumberOfPages >= 1);
        Assert.False(string.IsNullOrWhiteSpace(pdf.GetPage(1).Text));
    }

    [Fact]
    public void Every_text_line_of_the_cv_survives_into_the_pdf()
    {
        using var doc = WordDocument.Load(AssetPath);
        var pdfPath = ExportPdf(doc);

        var modelLines = ModelLines(doc).Select(Squash).Where(l => l.Length > 0).ToList();
        Assert.NotEmpty(modelLines);

        using var pdf = PdfDocument.Open(pdfPath);
        var pdfText = Squash(string.Join("\n", pdf.GetPages().Select(p => p.Text)));

        var missing = modelLines.Where(line => !pdfText.Contains(line)).ToList();

        Assert.True(
            missing.Count == 0,
            $"{missing.Count}/{modelLines.Count} model lines are missing from the PDF:" +
            string.Join("\n", missing.Take(20).Select(m => $"  - {m}")));
    }

    [Fact]
    public void The_cv_loads_its_bullet_list_as_list_items()
    {
        using var doc = WordDocument.Load(AssetPath);

        // The CV states its bullets through the ListBullet style, not on the paragraphs:
        // the load has to walk the style chain to see them as a list at all.
        Assert.NotEmpty(doc.Elements.OfType<WordListItem>());
    }

    [Fact]
    public void The_bullets_reach_the_pdf()
    {
        using var doc = WordDocument.Load(AssetPath);
        var pdfPath = ExportPdf(doc);

        using var pdf = PdfDocument.Open(pdfPath);
        var text = string.Join("\n", pdf.GetPages().Select(p => p.Text));

        Assert.Contains('•', text);
    }

    [Fact]
    public void The_page_geometry_of_the_cv_survives_the_export()
    {
        using var doc = WordDocument.Load(AssetPath);
        var pdfPath = ExportPdf(doc);

        using var pdf = PdfDocument.Open(pdfPath);
        var page = pdf.GetPage(1);

        // The .docx states its geometry; the PDF page must match it within a point.
        var model = doc.Model;
        if (model.PageWidthPt is double widthPt && model.PageHeightPt is double heightPt)
        {
            Assert.InRange(page.Width, widthPt - 1, widthPt + 1);
            Assert.InRange(page.Height, heightPt - 1, heightPt + 1);
        }

        // Whatever the geometry, the orientation must agree.
        var expectedLandscape = model.PageOrientation == WordPageOrientation.Landscape;
        Assert.Equal(expectedLandscape, page.Width > page.Height);
    }
}