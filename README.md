# FluentDocx

A modern, fluent .NET library to **create Word `.docx` files and export `.pdf`** — with
**no Microsoft Office dependency**, **no paid NuGet package**, and **no system binary** to
install. Cross-platform (Windows / macOS / Linux).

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

## Build from zero

```csharp
using FluentDocx.Model;

using var document = WordDocument.Create("rapport.docx");

document
    .AddHeading("Rapport annuel", 1)
    .AddParagraph("Voici le rapport de l'année 2026.")
    .AddHeading("Statistiques", 2)
    .AddTable(table =>
    {
        table.AddRow("Année", "Chiffre d'affaires");
        table.AddRow("2025", "150 000 €");
        table.AddRow("2026", "200 000 €");
    });

document.Save();             // writes rapport.docx (the path from Create)
document.SaveAs("rapport.pdf");
```

Run the example yourself:

```bash
dotnet run --project FluentDocx.Samples
```

## Export to PDF

PDF export is routed by extension, or forced explicitly:

```csharp
document.SaveAs("rapport.pdf");   // .pdf -> QuestPDF
document.SavePdf("output.pdf");    // always PDF, regardless of extension
document.SaveAs("report.docx");    // .docx -> Open XML SDK
document.Save();                   // reuses the path passed to Create(path)
```

`Save()` with no stored path, or an unrecognized extension, throws — there is no silent
fallback.

### Per-paragraph formatting

```csharp
document.AddParagraph(p =>
{
    p.Text = "Titre de section";
    p.Bold = true;
    p.Italic = false;
    p.FontSize = 14;
});
```

## Independence & dependencies

FluentDocx has exactly **two** dependencies, both free to use:

- **`DocumentFormat.OpenXml`** — MIT licensed.
- **`QuestPDF`** — community license, free while annual revenue is under $1 M.

QuestPDF pulls in SkiaSharp (native assets bundled as package resources, not a system binary).
There is **no** LibreOffice/`soffice`, **no** Word/COM, **no** paid package. "Zero binary"
means no *install-time* system binary; a bundled font (QuestPDF ships Lato) is an allowed
package resource, which is why PDF export needs no OS font.

## Status — v1 + v2 slice 1

v1 covers **build-from-zero** documents: paragraphs, headings (levels 1–9), tables (ragged rows
are normalized to the widest row), and basic per-paragraph/cell formatting (bold / italic /
font size). PDF output covers paragraphs, headings, and tables.

v2 slice 1 adds a **document-global header and footer**, the **`PAGE` / `NUMPAGES`** fields
(rendered as Word fields in the `.docx` and as QuestPDF page-number counters in the `.pdf`),
and **`AddSection()`** (a new section that starts on a new page). All three appear in both
serializers, and the v1 API is unchanged:

```csharp
document
    .Header(h => h.AlignLeft().Text("Confidentiel"))
    .Footer(f => f.AlignRight().Text("Page ").PageNumber().Text(" / ").TotalPages())
    .AddSection();
```

### Known limitations (v2 slice 1)

- The header/footer is **document-global**: there is no per-section distinct header/footer or
  per-section page geometry.
- **One alignment** per header/footer (no split left/right on the same line).
- Header/footer content is **plain text + fields** only (no bold / italic / font size inside
  them).
- Only the **`PAGE` / `NUMPAGES`** fields are implemented.

### Coming in v2

- Images
- Styles and fonts
- Internal / external hyperlinks
- Numbered / bulleted lists
- Document merge
- **Template engine** (`Open` + `Replace`, with fragmented `{{X}}` runs)
- Bookmarks and Word fields
- Document protection

## Develop

```bash
dotnet build     # multi-targets net8.0 / net9.0 / net10.0
dotnet test      # xUnit
```

Guard the dependency rule (must list only OpenXml + QuestPDF as direct deps):

```bash
dotnet list package --project FluentDocx/FluentDocx.csproj
```
