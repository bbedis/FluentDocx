# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## State

Build from zero, green on net8/9/10. The library covers v3.2 fully:
paragraphs, headings (1–9), tables with borders, cell shading, col-span, repeat header / cell config, per-paragraph and per-cell formatting (bold / italic / size / font name / color / alignment / spacing), document-global header & footer with PAGE/NUMPAGES fields, section breaks, images, hyperlinks, bulleted & numbered lists, named styles, document properties, template token replace, and multi-document merge — across both `.docx` and `.pdf`.

Design docs are the source of truth under `docs/superpowers/`:
v1: `2026-11-20-fluentdocx-design.md`, v2 slice 1:
`2026-11-22-fluentdocx-v2-headers-footers-design.md`, next slice:
`2026-11-23-fluentdocx-v3-reports-design.md` (not yet built).

## Goal

FluentDocx: a modern, fluent .NET library to create and manipulate Word `.docx` files with no
Microsoft Office dependency, plus PDF export. Multi-targets .NET 8/9/10.

## Hard constraints (do not violate)

- **Independent**: no paid NuGet package, no external system binary (no LibreOffice/`soffice`, no Word/COM).
- **Allowed deps only**: `DocumentFormat.OpenXml` (MIT) + `QuestPDF` (community license, free under $1M annual revenue). Nothing else.
- **Clean boundary**: the public API must never leak Open XML SDK or QuestPDF types. The in-memory document model is the public surface.
- "Zero binary" means no *install-time* system binary. Bundling a font (QuestPDF ships Lato) as a package resource is allowed.

## Architecture

The **in-memory document model is the source of truth**. Two serializers consume it:

- `IDocxSerializer` → `DocumentFormat.OpenXml` → `.docx`
- `IPdfExporter` → `QuestPDF` → `.pdf`

`WordDocument` is the fluent entry point and returns `this` (chainable). The model is **run-based**
(a paragraph is a sequence of runs, each carrying text + formatting) so the template engine
(`Replace("{{key}}")`) handles fragmented runs across multiple `<w:r>` elements.

The element hierarchy: `WordDocument` → `List<WordElement>` where each element is one of:
`WordParagraph`, `WordTable`, `WordImage`, `WordHyperlink`, `WordListItem`, `WordSection`.
Tables contain `WordRow`s; rows contain `WordCell`s. All support polymorphic `ApplyTo(target)` for clone-based merge and `Accept(visitor, container)` for rendering.

## Public API surface (reference)

| Category | Methods / Types |
|---|---|
| **Create** | `WordDocument.Create()`, `WordDocument.Create(path)` |
| **Load** | `WordDocument.Load(path)`, `WordDocument.Load(stream)`, `WordDocument.LoadAsync(path)` — loads an existing `.docx` into the model |
| **Merge** | `WordDocument.Merge(paths...)` — merges multiple `.docx` files; `MergeAsync(paths...)` — async variant |
| **Headings** | `AddHeading(text, level)` |
| **Paragraphs** | `AddParagraph(text)`, `AddParagraph(p => {…})`, `AddParagraph(r => r.Bold().Text("…"))` |
| **Tables** | `AddTable(t => { t.AddRow(…).AddRow(…).ColumnWidths(…).Borders(…).RepeatHeader(); })` |
| **Rows / Cells** | `row.AddCell(text)`, `row.AddCell(c => c.Bold = true)` |
| **Header / Footer** | `Header(h => h.AlignCenter().Text("…").PageNumber())`, `Footer(…)` |
| **Section** | `AddSection()` — new page break |
| **Images** | `AddImage(path)`, `AddImage(bytes, format)` with optional width/height |
| **Hyperlinks** | `AddHyperlink(text, url)` |
| **Lists** | `AddBullet(text)`, `AddNumber(text)` |
| **Styles** | `Style(name, s => { s.Bold = true; … })` + `p.StyleName = "name"` |
| **Properties** | `Properties(p => { p.Author = "…"; … })` |
| **Template** | `Replace(key, value)`, `Merge<T>(records, fill, outputPath, ext)` — `MergeAsync<T>` (async batch) |
| **Redact** | `Redact(selector)` — redacts text matching the selector function |
| **Save** | `Save()`, `SaveAs(path)`, `SavePdf(path)` — route by extension, sync |
| **SaveAsync** | `SaveAsync()`, `SaveAsAsync(path)`, `SavePdfAsync(path)` — same as sync but returns `Task` |

## Quality Gate

- **Test coverage ≥ 95%** — every new feature (unit tests + integration tests) must push total coverage to at least 95%. This is a hard rule: before any commit that introduces or modifies code, run `dotnet test --collect:"Coverage"`. If the reported line/branch coverage is below 95%, the commit is not ready. No exceptions.
- Every public API method must have at least one unit test exercising its direct path.
- Integration tests must verify both `.docx` (XML inspection) and `.pdf` (smoke test) outputs.
- All tests must pass after every task: `dotnet test`.

## Workflow

- Build: `dotnet build` (multi-targets net8/9/10)
- Test all: `dotnet test`
- Single test: `dotnet test --filter "FullyQualifiedName~NameOfTest"`
- Run sample: `dotnet run --project FluentDocx.Samples`
- Guard deps: `dotnet list package --project FluentDocx/FluentDocx.csproj` must show only OpenXml + QuestPDF

## Sample project coverage note

The `FluentDocx.Samples` project demonstrates only a small subset of the API
(heading, simple paragraph, header/footer, table via params rows, section break, save).
For full usage patterns see the README.md or the model classes under `FluentDocx/Model/`.
