using FluentDocx.Model;
using FluentDocx.Samples;

// ============================================================================
//  FluentDocx — Complete API Reference in One Run
//  
//  Every public method and pattern is demonstrated here.
//  Use this as the single source of "how to use" the library.
// ============================================================================

using var document = WordDocument.Create("samples-report.docx");

// --------------------------------------------------------------------------
//  1. Document Properties (Metadata)
// --------------------------------------------------------------------------
document.Properties(p =>
{
    p.Author     = "FluentDocx Team";
    p.Title      = "Complete API Reference Report";
    p.Subject    = "Feature demonstration";
    p.Keywords   = "docx, pdf, .NET, fluent, Word";
    p.Created    = new DateTime(2026, 1, 1);
    p.Modified   = DateTime.UtcNow;
});

// --------------------------------------------------------------------------
//  2. Headings (levels 1–9)
// --------------------------------------------------------------------------
document.AddHeading("Complete API Reference", 1);
document.AddParagraph("Every public method of FluentDocx demonstrated in one file.");

document.AddHeading("Table of Contents", 2);
document.AddParagraph("This document covers headings, paragraphs, tables, images, hyperlinks, lists, styles, properties, header/footer, section breaks, and the template engine.");

// --------------------------------------------------------------------------
//  3. Simple Paragraphs
// --------------------------------------------------------------------------
document.AddHeading("Paragraphs", 2);

document.AddParagraph("This is a simple body paragraph. No formatting, just text.");
document.AddParagraph("Another simple paragraph demonstrates multi-paragraph flow in both .docx and PDF.");

// --------------------------------------------------------------------------
//  4. Formatted Paragraphs (per-paragraph API)
// --------------------------------------------------------------------------
document.AddHeading("Formatted Paragraphs", 3);

document.AddParagraph(p =>
{
    p.Text = "This paragraph is bold.";
    p.Bold = true;
});

document.AddParagraph(p =>
{
    p.Text = "This paragraph is italic.";
    p.Italic = true;
});

document.AddParagraph(p =>
{
    p.Text = "Bold and italic combined.";
    p.Bold   = true;
    p.Italic = true;
});

document.AddParagraph(p =>
{
    p.Text = "Custom font size (18pt, Georgia).";
    p.FontSize = 18;
    p.FontName = "Georgia";
});

document.AddParagraph(p =>
{
    p.Text = "Center-aligned with spacing.";
    p.Alignment       = WordAlignment.Center;
    p.SpacingBefore   = 12;
    p.SpacingAfter    = 6;
});

document.AddParagraph(p =>
{
    p.Text = "Right-aligned paragraph on the right side.";
    p.Alignment = WordAlignment.Right;
});

document.AddParagraph(p =>
{
    p.Text = "Justified text spans multiple words and fills the entire line width evenly between margins.";
    p.Alignment = WordAlignment.Justify;
});

// --------------------------------------------------------------------------
//  5. Multi-Run Paragraphs (per-span formatting via WordRunBuilder)
// --------------------------------------------------------------------------
document.AddHeading("Multi-Run Paragraphs", 3);

document.AddParagraph(r =>
{
    r.Bold().Text("Bold text, ");
    r.Italic().FontSize(12).Text("italic and smaller");
    r.Color(WordColor.Red).Text(", then red");
    r.Text(". All in one paragraph.");
});

document.AddParagraph(r =>
{
    r.Bold().Text("Bold: ");
    r.Italic().Text("italic continues. ");
    r.Hyperlink("https://github.com").Text("(hyperlinked span)");
});

// --------------------------------------------------------------------------
//  6. Tables — Simple Rows
// --------------------------------------------------------------------------
document.AddHeading("Tables", 2);
document.AddParagraph("Basic table with simple (params-style) rows:");

document.AddTable(table =>
{
    table.AddRow("Product", "Q1", "Q2", "Q3");
    table.AddRow("Widget A", "$12,000", "$15,000", "$14,000");
    table.AddRow("Widget B", "$8,000",  "$9,500",  "$11,200");
    table.AddRow("Widget C", "$3,400",  "$4,100",  "$5,600");
});

document.AddParagraph("Columns are normalized to the widest row (4 columns).");

// --------------------------------------------------------------------------
//  7. Tables — Configured Rows & Cells
// --------------------------------------------------------------------------
document.AddHeading("Tables — Cell Formatting", 3);

document.AddTable(table =>
{
    // Header row with configured cells
    table.AddRow(row =>
    {
        row.AddCell(cell => { cell.Bold = true; cell.Text = "Feature"; });
        row.AddCell(cell => { cell.Text = "Status"; });
        row.AddCell("Notes");
    });

    // Configured rows with bold/shaded cells
    table.AddRow(row =>
    {
        row.AddCell(cell => { cell.Bold = true; cell.Text = "Bold"; });
        row.AddCell("✅");
        row.AddCell(cell => { cell.ShadeColor = WordColor.GrayLight; cell.Text = "Working"; });
    });

    table.AddRow(row =>
    {
        row.AddCell("Hyperlinks");
        row.AddCell(cell => { cell.Bold = true; cell.Text = "✅"; });
        row.AddCell("Supported in .docx & .pdf");
    });

    // Table-level settings (DOCX-only: borders and repeat header may not render in PDF)
    table.ColumnWidths(150, 80, 250);       // column widths in points
    table.Borders(WordBorder.Single);        // border style (None/Single/Double/Dashed/Dotted/Thick)
    table.RepeatHeader();                    // repeat first row on each page
});

// --------------------------------------------------------------------------
//  8. Hyperlinks
// --------------------------------------------------------------------------
document.AddHeading("Hyperlinks", 2);

document.AddParagraph("Click to visit ");
document.AddHyperlink("FluentDocx on GitHub", "https://github.com");
document.AddParagraph(". Open it in Word or your browser.");

// Also via multi-run:
document.AddParagraph(r =>
{
    r.Hyperlink("https://questpdf.com").Text("QuestPDF — the PDF engine behind this library");
});

// --------------------------------------------------------------------------
//  9. Lists (Bulleted & Numbered)
// --------------------------------------------------------------------------
document.AddHeading("Lists", 2);

document.AddParagraph("Bulleted list:");
document.AddBullet("First bullet point with a short description.");
document.AddBullet("Second bullet, also formatted.");
document.AddBullet("Third bullet spanning multiple features.");

document.AddParagraph("");  // spacer
document.AddParagraph("Numbered list:");
document.AddNumber("First numbered item — introduction to the concept.");
document.AddNumber("Second numbered item — practical application.");
document.AddNumber("Third numbered item — summary and next steps.");

// --------------------------------------------------------------------------
//  10. Images
// --------------------------------------------------------------------------
document.AddHeading("Images", 2);

// From a file path:
// document.AddImage("logo.png", widthPt: 200);

// From raw bytes (format detection from extension or explicit):
// byte[] imageBytes = File.ReadAllBytes("photo.jpg");
// document.AddImage(imageBytes, format: "jpeg");
// document.AddImage(imageBytes, format: "png", widthPt: 150);

document.AddParagraph(
    "Images are supported via AddImage(path) or AddImage(bytes, format). " +
    "Both render in .docx (as inline pictures) and PDF.");

// --------------------------------------------------------------------------
//  11. Named Styles
// --------------------------------------------------------------------------
document.AddHeading("Named Styles", 2);

document.Style("TitleLarge", s =>
{
    s.Bold       = true;
    s.Italic     = false;
    s.FontSize   = 20;
    s.FontName   = "Georgia";
    s.Color      = WordColor.Blue;
    s.Alignment  = WordAlignment.Center;
});

document.Style("AccentBox", s =>
{
    s.Bold       = true;
    s.Italic     = true;
    s.FontSize   = 13;
    s.FontName   = "Arial";
    s.Color      = WordColor.FromHex("FF6600");
    s.Alignment  = WordAlignment.Left;
});

document.AddParagraph(p =>
{
    p.Text = "This paragraph uses the TitleLarge style.";
    p.StyleName = "TitleLarge";
});

document.AddParagraph(p =>
{
    p.Text = "This paragraph uses the AccentBox style with a custom color.";
    p.StyleName = "AccentBox";
});

document.AddParagraph("Styles without StyleName — plain text, no style applied.");

// --------------------------------------------------------------------------
//  12. Header & Footer
// --------------------------------------------------------------------------
document.AddHeading("Header & Footer", 2);

// Header examples — each Header() call overwrites the previous (last wins).
// For multi-line headers, chain Text() calls in a single Header().
document.Header(h => h.AlignCenter().Text("Report Title  |  Page Numbering Active"));
document.Header(h => h.AlignRight().Text("Author: FluentDocx Team"));

// Footer with page numbers (PAGE and NUMPAGES fields):
document.Footer(f => f.AlignCenter()
    .Text("Page ").PageNumber().Text(" of ").TotalPages()
    .Text("  |  ")
    .Text("FluentDocx © 2026"));

// Simple left footer:
// document.Header(h => h.AlignLeft().Text("CONFIDENTIAL — Internal Use Only"));
// document.Footer(f => f.AlignLeft().Text("Draft — Not for Distribution"));

// Simple right footer:
// document.Footer(f => f.AlignRight().Text("Generated on " + DateTime.Now.ToString("dd MMM yyyy")));

document.AddParagraph(
    "Header and footer appear on every page in both .docx and PDF output.");

// --------------------------------------------------------------------------
//  13. Section Breaks
// --------------------------------------------------------------------------
document.AddHeading("Section Breaks", 2);

document.AddParagraph("Content before the section break. This is paragraph one of the first section.");

document.AddSection();   // starts a new section on a fresh page

document.AddParagraph("This content follows a section break and begins on a new page in both output formats.");
document.AddHeading("New Section Content", 2);
document.AddParagraph("The AddSection() method inserts a WordSection element that the serializers translate to:");
document.AddBullet("DOCX — w:sectPr (SectionStart = nextPage)");
document.AddBullet("PDF — PageBreak() in QuestPDF layout");

// --------------------------------------------------------------------------
//  14. Template Engine (Replace Tokens)
// --------------------------------------------------------------------------
document.AddHeading("Template Engine", 2);

document.AddParagraph("The Replace method substitutes {{key}} tokens across all paragraph text:");

using var templateDoc = WordDocument.Create("template-output.docx");

templateDoc.AddParagraph("Report for: {{Name}}");
templateDoc.AddParagraph("Year: {{Year}}, Department: {{Department}}");
templateDoc.AddParagraph("Total Revenue: ${{Revenue}}");
templateDoc.AddParagraph("Status: {{Status}}");

templateDoc.Replace("Name", "Acme Corp");
templateDoc.Replace("Year", "2026");
templateDoc.Replace("Department", "Engineering");
templateDoc.Replace("Revenue", "1,250,000");
templateDoc.Replace("Status", "Complete");

// Multi-run aware: a single paragraph split across multiple runs also gets replaced correctly.
templateDoc.AddParagraph(p =>
{
    p.Text = "Token test: {{Name}} in year {{Year}}";
});
templateDoc.Replace("Name", "Beta Industries");
templateDoc.Replace("Year", "2027");

// Save the populated template before it gets disposed.
templateDoc.Save();

document.AddParagraph(
    "Open template-output.docx to see the populated template. Replace() works across all paragraphs, " +
    "including multi-run text splits.");

// --------------------------------------------------------------------------
//  15. Merge Documents from Data (Batch Generation)
// --------------------------------------------------------------------------
document.AddHeading("Merge — Batch Document Generation", 3);

document.AddParagraph(
    "Merge() clones the template, fills each record, and writes one file per record. " +
    "See FluentDocx/Model/WordDocument.cs for full API signature.");

// Example call (uncomment to generate files in _merge/ folder):
// document.Merge(records, (rec, doc) =>
// {
//     doc.AddHeading($"{rec.Name} Report", 1);
//     doc.AddParagraph($"Department: {rec.Department}");
//     doc.AddParagraph($"Revenue: {rec.Revenue}");
// }, "_merge/", "docx");
// Output: _merge/0.docx (Acme), _merge/1.docx (Globex), _merge/2.docx (Initech)

document.AddParagraph(
    "The Merge method takes: records, a fill lambda (rec, doc => { ... }), output path, and extension.");

// --------------------------------------------------------------------------
//  15b. LoadAsync & MergeAsync<T>
// --------------------------------------------------------------------------
document.AddHeading("LoadAsync & MergeAsync", 2);

var v4TemplatePath = "v4-template.docx";

// Create template file (if not already there).
if (!File.Exists(v4TemplatePath))
{
    using var createTmpl = WordDocument.Create(v4TemplatePath);
    createTmpl.AddParagraph("Loaded from: {{Source}}");
    createTmpl.Replace("Source", "external docx file");
    createTmpl.Save();
}

// LoadAsync — async variant of WordDocument.Load.
var loadedDoc = await WordDocument.LoadAsync(v4TemplatePath);
Console.WriteLine($"LoadAsync: read {loadedDoc.Elements.Count} elements from '{v4TemplatePath}'.");

// MergeAsync<T> — async batch generation (replaces sync Merge).
using var mergeTmpl2 = WordDocument.Create();
mergeTmpl2.AddParagraph("Org: {{Name}}");
mergeTmpl2.AddParagraph("Team: {{Dept}}");

await mergeTmpl2.MergeAsync(new _MergeRec[]
{
    new() { Name = "Alpha", Dept = "R&D" },
    new() { Name = "Beta",  Dept = "Ops" },
}, (rec, doc) => {
    doc.Replace("Name", rec.Name);
    doc.Replace("Dept",  rec.Dept);
    return Task.CompletedTask;
}, "_merge/", "docx");

Console.WriteLine($"MergeAsync<T>: wrote 2 documents to _merge/.");

// --------------------------------------------------------------------------
//  16. v4 — Load, Merge, Append, Redact
// --------------------------------------------------------------------------
document.AddHeading("v4: Load / Merge / Append / Redact", 2);

// Create a template .docx file to load back later.
var doc2Path = "v4-second.docx";
using var doc2 = WordDocument.Create(doc2Path).AddParagraph("Appended second document.");
doc2.Save();

var merged = WordDocument.Merge(v4TemplatePath, doc2Path);
Console.WriteLine($"Merged: {merged.Elements.Count} total elements.");

// Append programmatically (no file I/O).
using var appendedDoc = WordDocument.Create().AddHeading("Appended via code", 1);
appendedDoc.Append(loadedDoc);
appendedDoc.SaveAs("v4-append-output.docx");
Console.WriteLine($"Append output: v4-append-output.docx");

// Redact sensitive content from a loaded document.
var secretPath = "v4-secret.docx";
using var secretDoc = WordDocument.Create(secretPath)
    .AddParagraph("CONFIDENTIAL — internal use only.")
    .AddParagraph("Safe public information here.");
secretDoc.Save();

var redacted = WordDocument.Load(secretPath);
redacted.Redact(x => x == "CONFIDENTIAL");
redacted.SaveAs("v4-redacted.docx");
Console.WriteLine($"Redacted output: v4-redacted.docx");

// Clean up temp files.
foreach (var p in new[] { v4TemplatePath, doc2Path })
    if (File.Exists(p)) File.Delete(p);

// --------------------------------------------------------------------------
//  17. Saving — All Paths
// --------------------------------------------------------------------------
document.AddHeading("Saving", 2);

document.AddParagraph("Save() reuses the path from Create(path).");
document.AddParagraph("SaveAs(path) routes by extension: .docx → Open XML, .pdf → QuestPDF.");
document.AddParagraph("SavePdf(path) forces PDF regardless of extension.");
document.AddParagraph(
    "Save() with no stored path or an unrecognized extension throws — no silent fallback.");

// Asynchronous save methods — same routing, but return Task for async contexts:
// document.SaveAsync();             // same as Save(), but async
// document.SaveAsAsync("report.pdf"); // routes by extension, async
// document.SavePdfAsync("output.pdf"); // forces PDF export, async

// --------------------------------------------------------------------------
//  Now save everything
// --------------------------------------------------------------------------
document.Save();           // -> samples-report.docx (the path from Create above)
document.SaveAs("samples-report.pdf");  // explicit .pdf routing

Console.WriteLine("OK");
Console.WriteLine($"Wrote samples-report.docx and samples-report.pdf in {Directory.GetCurrentDirectory()}.");
Console.WriteLine($"Also wrote template-output.docx (template engine demo).");
