# FluentDocx — Feature Specification

**Corrected 2026-12-06.** The previous version of this document mixed two things it should never have mixed: what the library *is*, and what someone hoped it would become. It listed a `FluentDocx.Template` assembly and marked it "✅ Done" — the project was never created. It described `ParseMode.Strict`/`Lenient` and a `DocFormatException`; neither exists anywhere in the repo. It claimed `TreatWarningsAsErrors=true` for the solution; that setting appears only in `FluentDocx.CvStudio`. It listed "themes" as a core feature; no file in the core library mentions themes at all.

This version separates **verified reality** (§3) from **planned work** (§6). Nothing in §3 is aspirational; every item there was checked against the code on 2026-12-06.

---

## 1. Vision & scope

**FluentDocx is a `.docx` engineering library.** Creating and manipulating Word documents is the product. PDF export is a *feature of it*, not its purpose — the library does not attempt to reproduce Microsoft Word's page-layout engine, and no dependency choice could make it.

Target: **.NET 8 / 9 / 10**, latest stable C#, no Microsoft Office, no Word interop, no install-time system binary.

Two things FluentDocx is *not*:

- **Not an Aspose.Words equivalent.** DOM-level feature coverage is reachable; **output fidelity is not**. Aspose ships its own page-layout engine (its NuGet package pulls `SkiaSharp` to do this). FluentDocx renders PDF through QuestPDF, a different engine with different characteristics. The gap is structural and is stated rather than hidden.
- **Not a layout engine.** See above. Effort goes into the document object model and document operations, not into page geometry.

---

## 2. Design principles

- **The in-memory document model is the source of truth.** Serializers consume it; they do not define it.
- **Run-based model.** A paragraph is a sequence of runs, each carrying text plus formatting. This is what lets template replacement work across runs fragmented into multiple `<w:r>` elements.
- **Stream-first I/O.** Operations accept and return `Stream`s where a stream is meaningful.
- **Clean boundary.** The public API never leaks Open XML SDK, QuestPDF, PdfPig or SkiaSharp types. The document model is the public surface.
- **One assembly per genuine product.** An assembly boundary is earned by an independently versioned public contract that a different codebase compiles against — not by a plan's file list. This principle is why the layout is being collapsed (§4).

---

## 3. What exists today (verified 2026-12-06)

### 3.1 Core library — `FluentDocx`

| Area | Supported |
|---|---|
| **Structure** | paragraphs, headings (levels 1–9), section breaks, page orientation, watermarks |
| **Tables** | borders, cell shading, column spans, repeat-header rows, per-cell configuration, explicit column widths |
| **Text & formatting** | bold, italic, size, font name, color, alignment, spacing — per paragraph, per run, per cell, per style |
| **Lists** | bulleted and numbered |
| **Headers / footers** | document-global, with `PAGE` / `NUMPAGES` fields |
| **Images** | from path or bytes, optional width/height |
| **Hyperlinks** | text + URL |
| **Styles** | named styles applied per paragraph |
| **Properties** | author, title and related document metadata |
| **Fields** | `WordField` with a 27-member `WordFieldKind`; emitted as a canonical begin/code/separate/result/end run sequence |
| **Bookmarks** | `WordBookmark`, serialized as `bookmarkStart` / `bookmarkEnd` sharing an id |
| **Notes & comments** | `WordFootnote`, `WordEndnote`, `WordComment`, each with its own OOXML part |
| **Content controls** | `WordContentControl` — a `w:sdt` with a tag, an optional alias and text |
| **Table of contents** | `WordTableOfContents` — a `TOC` field with a configurable heading-level range; Word builds the entries |
| **Template replacement** | `Replace("{{key}}", value)` — scalar token replacement across fragmented runs |
| **Template blocks** | `ApplyTemplate(data)` — `{{#each}}` / `{{#if}}` over a data object, nested, with tokens bound by property name |
| **Template schema** | `InspectTemplate()` — the tokens, loops and conditionals a template contains, before rendering |
| **Batch merge** | `Merge<T>(records, fill, …)` and `MergeAsync<T>` |
| **Multi-document merge** | `WordDocument.Merge(paths…)`, `MergeAsync` |
| **Split** | `SplitBySection()` — one document per section break; content only, no styles or page content |
| **Compare** | `CompareWith(other)` — a positional report of what was added, removed or changed |
| **Tracked changes** | `WordRevision` — `w:ins` / `w:del`, resolved by `AcceptTrackedChanges()` / `RejectTrackedChanges()` |
| **Redaction** | `Redact(selector)` — removes text matching a predicate |
| **Load** | `Load(path)`, `Load(stream)`, `LoadAsync(path)` |
| **Save** | `Save()`, `SaveAs(path)`, `SavePdf(path)` and async variants, routed by extension |
| **Output** | `.docx` and `.pdf` |

**Test state:** 645 tests pass (622 core + 23 CvStudio), 0 failures. Line coverage 99.56% (`FluentDocx`), 89.35% branch. Dependencies: `DocumentFormat.OpenXml` 3.5.1 + `QuestPDF` 2026.9.2, nothing else. Engine strategies are configured **per document** through `EngineOptions` — not process-globally.

**Layout** (v7 §A.2, §B.2): `Model/` holds the elements and `DocumentModel`, the content owner; `Serialization/` holds the writers, the loader, the redactors and `DocumentOutput`, which routes a path to a writer; `Template/` holds `TokenReplacer` and `BatchRenderer`. `WordDocument` is the fluent builder over all of them and owns no state of its own beyond the model it accumulates into.

**Template blocks (v7 §D.2).** `ApplyTemplate(data)` binds by public property name, case-insensitive, innermost scope first — so `{{Label}}` inside `{{#each Rows}}` resolves against the item and falls back to the document's data. A block is **paragraph-level**: its opener and closer each sit on a paragraph of their own, and those marker paragraphs are consumed. A block whose opener and closer share one paragraph is *left as written* rather than half-expanded — the same rule as an unbound token, which stays visible instead of vanishing. Inline blocks are a later slice.

**DOM completion (v7 §C.1) landed two of its three items.** `WordContentControl` and `WordTableOfContents` are new element types, reachable through `AddElements([...])` and emitted by both serializers. The third — legacy form fields (`w:ffData`) — was **not** built: content controls are the ECMA-376 standard for fillable regions, and a second, deprecated path to the same capability would double the DOM surface for one job. Revisit if a consumer needs the compatibility path. Note also that `WordContentControl` models the *plain-text* control only; the typed variants (checkbox, drop-down, picture, date) each need their own property element and are additive when a consumer asks.

### 3.2 CV Studio — `FluentDocx.CvStudio`

A genuinely separate product with its own domain model: `CvTemplateEngine.RenderAsDocument` (4 overloads), `FluentCvBuilder`, `CvDataModel`, `CvTheme`, `CvLayoutPreset`, `CvSpacing`, `CvAvatarFit`, proficiency indicators (bar / dot / pill), and layout blocks for summary, experience, education, skills, languages, projects, certifications and avatar.

**Seven** built-in themes — `Navy`, `Charcoal`, `SageTeal`, `CoralTerracotta`, `ExecutiveBlue`, `Minimalist`, `ReferenceTemplate` — plus `CvThemes.Custom(...)`.

*Fixed 2026-12-06 (v7 §C.3).* `ResolveRenderer` mapped only `CvLayoutPreset.ReferenceTemplate` to a renderer; the other five presets fell through to an error instructing the user to call `FluentCvBuilder.AddRenderer()` — **a method that did not exist**, and `ILayoutRenderer` is internal, so no consumer could have registered a renderer either. The five unimplemented presets (`Executive`, `SidebarLeft`, `SidebarRight`, `Compact`, `Classic`) are removed from the enum rather than left as surface that only produces a misleading error. Adding an archetype back is additive, and it arrives with its renderer.

---

## 4. Assembly layout

### 4.1 Was 9 projects, 4 of which were dead or broken — collapsed 2026-12-06

| Project | State |
|---|---|
| `FluentDocx` | **Live.** The product |
| `FluentDocx.Tests` | **Live.** 501 tests |
| `FluentDocx.CvStudio` | **Live.** Separate product |
| `FluentDocx.CvStudio.Tests` | **Live.** 23 tests |
| `FluentDocx.Samples` | **Live.** Exercises the whole public surface from another assembly, with no `InternalsVisibleTo` — the portability proof. Artifacts land in `samples-output/` |

Deleted, each verified dead before removal:

| Project | Why it went |
|---|---|
| `FluentDocx.Abstractions` | 20 public interfaces, 16 with zero implementers; its five exception types were never thrown. Its type-erased contract layer forced a box/unbox on every serialize and made `Redact` hard-downcast |
| `FluentDocx.Internal` | 8 helpers, all `internal`, no `InternalsVisibleTo` — unreachable by the one project that referenced it |
| `FluentDocx.Commands` | No consumer, no test; `CommandFactory.Create` threw for its own registered defaults |
| `FluentDocx.Events` | No consumer, no test; `Publish<T>()` threw for every event type |

### 4.2 Now 5 projects, plus a conversion assembly when earned

```
FluentDocx            ← the .docx engine and its PDF export feature
├── FluentDocx.Tests
├── FluentDocx.CvStudio
│   └── FluentDocx.CvStudio.Tests
└── FluentDocx.Samples
```

`Abstractions`, `Internal`, `Commands` and `Events` are deleted. Shared utilities live as `internal` types in the folder matching their namespace, inside the assembly that uses them. A helper becomes a project only when a second codebase must compile against it.

Inside `FluentDocx`, the folders are `Model/`, `Serialization/`, `Template/` and (from v7 §C.2) `Operations/`. `WordDocument` no longer holds the template engine or the I/O routing — those are `Template/` (`TokenReplacer`, `TemplateEngine`, `TemplateScope`, `BatchRenderer`) and `Serialization/DocumentOutput`.

`FluentDocx.Conversion` is **not** part of the collapse — it is added later, only when a conversion feature actually needs `PdfPig` or `SkiaSharp`, so that consumers who only write `.docx` never download platform-native rasterizer assets.

---

## 5. Dependencies

Amended 2026-12-06 in `CLAUDE.md`. The previous rule — "OpenXml + QuestPDF, nothing else" — made digital signatures, PDF→DOCX and DOCX→Image unbuildable. Each addition is tied to the feature that requires it.

| Package | License | Enables | Status |
|---|---|---|---|
| `DocumentFormat.OpenXml` | MIT | `.docx` read/write | **in use**, 3.5.1 |
| `QuestPDF` | community (free under $1M revenue) | `.pdf` export | **in use**, 2026.9.2 |
| `System.Security.Cryptography.Pkcs` | MIT, Microsoft first-party | digital signatures — `SignedCms` signs and verifies CMS/PKCS#7 | permitted, not yet added |
| `PdfPig` | Apache-2.0 | PDF → `.docx` | permitted, not yet added |
| `SkiaSharp` | MIT | `.docx` → image | permitted, **last priority** |
| `BenchmarkDotNet` | MIT | benchmarks | permitted, test-only |

`SkiaSharp` ships platform-native assets inside its NuGet packages rather than requiring an installed binary. That is an accepted, documented deviation — Aspose.Words takes the same approach.

---

## 6. Planned work

Ordered by what the library is *for*. Full detail in `docs/superpowers/plans/`.

1. **Collapse the solution** — ✅ done. The four dead assemblies are deleted and `FluentDocx` is restructured into `Model/`, `Serialization/` and `Template/`; `Operations/` arrives with the document-operations step.
2. **Template engine** — ✅ done. Loops and conditionals (§D.2), content controls round-tripping through `Load` (§D.3) and schema extraction (§D.4).
3. **DOM completion** — ✅ mostly done (§C.1): table of contents and content controls landed; legacy form fields were declined — see the note under §3.1.
4. **Document operations** — ✅ mostly done. Split, compare and tracked changes are built; merge moved into `Operations/`. Redaction's strategies stay in `Serialization/` — see the note under §3.1.
5. **CV template fidelity** — next (§D2), inserted before signatures at the product owner's request. Per-side borders and a rule primitive, a CvStudio layout for the supplied "Benjamin Leroy" template, and bundling a font. Absolute positioning is recorded as declined (§D2.4): the second supplied template is 40 absolutely-positioned shapes with text boxes, which this engine cannot express.
6. **Conversion** — DOCX → HTML, DOCX → Markdown (no new dependency), then PDF → DOCX via `PdfPig`.
7. **Signatures** — via `System.Security.Cryptography.Pkcs`.
8. **DOCX → image** — last. Via `SkiaSharp`.
9. **Quality** — integration tests, benchmarks.

### Explicitly out of scope

| Capability | Why |
|---|---|
| Word-grade page-layout fidelity | Requires a layout engine. Not a dependency problem — a different product |
| DOC / ODT / RTF / EPUB round-tripping | Each needs a format parser outside the permitted set |
| OLE objects, ActiveX, VBA projects | High-risk binary manipulation; nothing in the repo needs them |
| SmartArt | Not model-editable even in Aspose.Words |
| AI features (grammar, summarize, translate) | Cloud-based in every implementation; requires a provider API key |
| Absolute positioning, text boxes, vector shapes | Not a layout engine. The supplied "Alexandre Richard" template is 40 absolutely-positioned shapes with text boxes — see §D2.4 of the v7 plan |

Absence here is a decision, not an oversight.