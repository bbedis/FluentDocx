# FluentDocx

A modern, fluent .NET library to **create Word `.docx` files and export `.pdf`** — with
**no Microsoft Office dependency**, **no paid NuGet package**, and **no system binary** to
install. Cross-platform (Windows / macOS / Linux). Targets .NET 8, 9 and 10.

FluentDocx builds a document through a readable, chainable API on top of an in-memory model.
That model is the single source of truth consumed by two serializers:

| Serializer | Backend | Output |
| --- | --- | --- |
| `IDocxSerializer` | `DocumentFormat.OpenXml` | `.docx` |
| `IPdfExporter` | `QuestPDF` | `.pdf` |

The public API never leaks Open XML SDK or QuestPDF types.

## Install

```bash
dotnet add package FluentDocx
```

## Quick Start

```csharp
using FluentDocx.Model;

using var document = WordDocument.Create("rapport.docx");

document
    .AddHeading("Rapport annuel", 1)
    .AddParagraph("Voici le rapport de l'année 2026.")
    .Header(h => h.AlignCenter().Text("Confidentiel"))
    .Footer(f => f.AlignRight().Text("Page ").PageNumber().Text(" / ").TotalPages())
    .Save();
```

## API Reference

### Document Creation

```csharp
// Create with no stored path (must call SaveAs(path) explicitly)
var document = WordDocument.Create();

// Create and store the output path for later Save()
var document = WordDocument.Create("output.docx");
```

### Load Documents

```csharp
// Synchronous load
var document = WordDocument.Load("template.docx");

// Asynchronous load
var document = await WordDocument.LoadAsync("template.docx");
```

Load reads an existing `.docx` file into the in-memory model, enabling template fill, merge, and redact workflows.

### Headings & Paragraphs

```csharp
document.AddHeading("Main Title", 1);   // Level 1–9, default 1
document.AddHeading("Subtitle", 2);
document.AddParagraph("Body text goes here.");

// Per-paragraph formatting
document.AddParagraph(p =>
{
    p.Text = "Styled paragraph";
    p.Bold = true;
    p.Italic = true;
    p.FontSize = 14;
    p.FontName = "Georgia";
    p.Alignment = WordAlignment.Center;
    p.SpacingBefore = 6;
    p.SpacingAfter = 6;
});

// Multi-run paragraph (per-span formatting)
document.AddParagraph(r =>
{
    r.Bold().Text("Bold text");
    r.Italic().FontSize(12).Text(" Italic, smaller");
    r.Color(WordColor.Red).Text(" and red");
    r.Hyperlink("https://example.com").Text("a link");
});
```

### Tables

```csharp
document.AddTable(table =>
{
    // Simple rows (cell count normalized to widest row)
    table.AddRow("Column A", "Column B");
    table.AddRow("Row 1", "Value 1");
    table.AddRow("Row 2", "Value 2");

    // Configured rows & cells
    table.AddRow(row =>
    {
        row.AddCell("Bold cell").Bold = true;
        row.AddCell("Shaded").ShadeColor = WordColor.GrayLight;
    });

    // Table-level options
    table.ColumnWidths(150, 200);           // column widths in points
    table.Borders(WordBorder.Single);       // border style (None/Single/Double/Dashed/Dotted/Thick)
    table.RepeatHeader();                   // repeat first row on each page (PDF)
});
```

### Header & Footer

```csharp
document.Header(h => h.AlignLeft().Text("My Report"));
document.Footer(f => f.AlignCenter()
    .Text("Page ").PageNumber().Text(" of ").TotalPages());
```

Alignment options: `AlignLeft()`, `AlignCenter()`, `AlignRight()`.
Content: literal `Text()` spans and page fields `PageNumber()`, `TotalPages()`.

### Section Breaks

```csharp
document.AddSection();   // starts new section on a fresh page
```

### Images

```csharp
// From file path
document.AddImage("logo.png", widthPt: 200);

// From raw bytes
byte[] imageBytes = File.ReadAllBytes("photo.jpg");
document.AddImage(imageBytes, format: "jpeg");
```

Supported formats: PNG, JPEG, GIF, BMP, WebP.

### Hyperlinks

```csharp
document.AddHyperlink("Visit our website", "https://example.com");
```

### Lists

```csharp
document.AddBullet("First bullet point");
document.AddBullet("Second bullet point");
document.AddNumber("First numbered item");
document.AddNumber("Second numbered item");
```

### Styles

```csharp
document.Style("Highlight", s =>
{
    s.Bold = true;
    s.Italic = false;
    s.FontSize = 14;
    s.FontName = "Georgia";
    s.Color = WordColor.Blue;
    s.Alignment = WordAlignment.Center;
});

// Apply a named style to a paragraph
document.AddParagraph(p =>
{
    p.Text = "Styled with named style";
    p.StyleName = "Highlight";
});
```

### Document Properties

```csharp
document.Properties(p =>
{
    p.Author = "Jane Doe";
    p.Title = "Annual Report 2026";
    p.Subject = "Financial Summary";
    p.Keywords = "finance, annual, report";
    p.Created = new DateTime(2026, 1, 1);
    p.Modified = DateTime.Now;
});
```

### Template Engine (Replace Tokens)

```csharp
using var document = WordDocument.Create("template.docx");
document.AddParagraph("Report for {{Name}} — Year: {{Year}}");
document.Replace("Name", "Jane Doe");
document.Replace("Year", "2026");
document.Save();
```

### Merge Documents from Data

```csharp
var records = new { Name = "Alice", Department = "Engineering" }[]
{
    new { Name = "Alice", Department = "Engineering" },
    new { Name = "Bob",   Department = "Marketing" },
};

using var template = WordDocument.Create();
template.AddParagraph("Name: {{Name}}");
template.AddParagraph("Dept:  {{Department}}");

template.Merge(records, (rec, doc) =>
{
    doc.Replace("Name", rec.Name);
    doc.Replace("Department", rec.Department);
}, "output/docs/", "docx");
// Produces: output/docs/0.docx, output/docs/1.docx, …

// Asynchronous batch generation
await template.MergeAsync(records, (rec, doc) =>
{
    doc.Replace("Name", rec.Name);
    doc.Replace("Department", rec.Department);
}, "output/docs/", "docx");
// Produces: output/docs/0.docx, output/docs/1.docx, …
```

### Saving

#### Synchronous

```csharp
document.Save();              // reuses path from Create(path), throws if none
document.SaveAs("report.pdf"); // routes by extension (.docx or .pdf)
document.SavePdf("output.pdf"); // forces PDF export regardless of extension
```

`Save()` with no stored path, or an unrecognized extension, throws — there is no silent fallback.

#### Asynchronous

```csharp
await document.SaveAsync();             // same as Save(), but async
await document.SaveAsAsync("report.pdf"); // routes by extension, async
await document.SavePdfAsync("output.pdf"); // forces PDF export, async
```

Async save methods return `Task` so they can be awaited in async contexts (ASP.NET pipelines, file operations, etc.). They use a MemoryStream internally to ensure the serializer gets a seekable stream, then write the buffer to disk asynchronously.

## Engine configuration

The strategies — the `.docx` serializer, the `.pdf` exporter, the loader and the redactor — are
configured **per document**, not process-globally. Two documents in the same process can use
different strategies without interfering with each other.

```csharp
using FluentDocx.Serialization;

var options = EngineOptions.Default with
{
    Docx     = () => new MyDocxSerializer(),      // Func<IDocxSerializer>
    Redactor = () => new RegexRedactor(@"\d+"),   // Func<IDocxRedactor>
};

var doc = WordDocument.Create(options);
doc.SaveAs("report.docx");

var loaded = WordDocument.Load("input.docx", options);
```

`EngineOptions.Default` uses Open XML for `.docx`, QuestPDF for `.pdf`, `OpenXmlDocxLoader`
for loading and `ExactMatchRedactor` for redaction. Every property is `init`-only, so a
document's strategies are fixed when it is constructed and cannot change underneath it.

## Export to PDF

PDF export uses QuestPDF under the hood and supports paragraphs, headings, tables (with border styling), images, hyperlinks, lists, headers/footers (including page numbers), and section breaks. Route by file extension (`SaveAs`) or force PDF (`SavePdf`).

```csharp
document.SaveAs("rapport.pdf");   // .pdf -> QuestPDF
document.SavePdf("output.pdf");    // always PDF, regardless of extension
document.SaveAs("report.docx");    // .docx -> Open XML SDK
```

## Dependencies & Independence

FluentDocx has exactly **two** dependencies, both free to use:

- **`DocumentFormat.OpenXml`** — MIT licensed.
- **`QuestPDF`** — community license, free while annual revenue is under $1 M.

There is **no** LibreOffice/`soffice`, **no** Word/COM, **no** paid package. "Zero binary"
means no *install-time* system binary; a bundled font (QuestPDF ships Lato) is an allowed
package resource.

## Status — v3.2 (current)

The library supports: paragraphs, headings (levels 1–9), tables with cell-level formatting and borders (including col-span, repeat header, shading), per-paragraph/cell formatting (bold / italic / font size / font name / color / alignment / spacing), header/footer with PAGE/NUMPAGES fields, section breaks, images, hyperlinks, bulleted & numbered lists, named styles, document properties, template token replacement, and multi-document merge — across both `.docx` and `.pdf`.

### Roadmap

- **v1**: Build-from-zero .docx + PDF export (complete).
- **v2.1**: Section breaks, document-global header/footer, PAGE/NUMPAGES fields (complete).
- **v3.1**: Rich multi-run text (`WordRunBuilder`), named styles, metadata properties, per-element alignment/spacing (complete).
- **v3.2**: Tables v2 — borders, shading, column widths, repeat header, cell col-span (complete).

### Known limitations

- Header/footer is **document-global** (no per-section distinct header/footer).
- **One alignment** per header/footer block (no mixed left/right on the same line).
- Header/footer content supports only plain text + PAGE/NUMPAGES fields (no bold / italic / font size inside them).
- Lists are single-level only (nested lists deferred).
- Tables: ragged rows are normalized to the widest row; no per-cell merging via col-span in v1.

## Develop

```bash
dotnet build     # multi-targets net8.0 / net9.0 / net10.0
dotnet test      # xUnit
```

Run the sample project:

```bash
dotnet run --project FluentDocx.Samples
```

Guard the dependency rule (must list only OpenXml + QuestPDF):

```bash
dotnet list package --project FluentDocx/FluentDocx.csproj
```
