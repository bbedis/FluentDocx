# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## State

Scaffolded and green. **v1** (build-from-zero) and **v2 slice 1** are implemented; the suite is
green on net8/9/10 (build clean, tests passing). Design docs are the source of truth under
`docs/superpowers/`: v1 `2026-11-20-fluentdocx-design.md`, v2 slice 1
`2026-11-22-fluentdocx-v2-headers-footers-design.md`, and the next slice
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
(a paragraph is a sequence of runs, each carrying text + formatting) so the v2 template engine
(fragmented `{{X}}` across multiple `<w:r>`) becomes additive, not a rewrite of both serializers.
`SaveAs(path)` routes by extension; `SavePdf(path)` is explicit. `Save()` with no path reuses the
path from `Create(path)` or throws; an unknown extension throws (no silent fallback).

## v1 scope (build-from-zero)

`Create`/`Create(path)`, `AddHeading`, `AddParagraph`, `AddTable(builder => builder.AddRow(...))`,
`Save`/`SaveAs`/`SavePdf`, basic bold/italic/size formatting. PDF = QuestPDF for paragraphs/headings/tables.
Tests: docx round-trip (re-open the produced file, assert content) + PDF smoke (file produced, expected page count).

**v2 slice 1 (done)**: document-global header/footer, `PAGE`/`NUMPAGES` fields, `AddSection()`.
**Still deferred**: images, styles/fonts, hyperlinks, numbered/bulleted lists, document merge,
template engine, bookmarks/Word fields, protection.

## Workflow (once the `.sln` exists — after writing-plans + scaffold)

- Build: `dotnet build` (multi-targets net8/9/10)
- Test all: `dotnet test`
- Single test: `dotnet test --filter "FullyQualifiedName~NameOfTest"`
- Run a sample: `dotnet run --project FluentDocx.Samples`
- Guard the dependency rule: `dotnet list package --project FluentDocx/FluentDocx.csproj` must show only OpenXml + QuestPDF.

## Planned structure

`FluentDocx/` (class lib, multi-target), `FluentDocx.Tests/`, `FluentDocx.Samples/`, `FluentDocx.slnx`.
Intended package license: MIT.
