# FluentDocx — Feature Specification

**Corrected 2026-12-06.** The previous version of this document mixed two things it should never have mixed: what the library *is*, and what someone hoped it would become. It listed a `FluentDocx.Template` assembly and marked it "✅ Done" — the project was never created. It described `ParseMode.Strict`/`Lenient` and a `DocFormatException`; neither exists anywhere in the repo. It claimed `TreatWarningsAsErrors=true` for the solution; that setting appears only in `FluentDocx.CvStudio`. It listed "themes" as a core feature; no file in the core library mentions themes at all.

This version separates **verified reality** (§3) from **planned work** (§6). Nothing in §3 is aspirational; every item there was checked against the code on 2026-12-06.

---

## 1. Vision & scope

**FluentDocx is a `.docx` engineering library.** Creating and manipulating Word documents is the product. PDF export is a *feature of it*, not its purpose — the library does not attempt to reproduce Microsoft Word's page-layout engine, and no dependency choice could make it.

Target: **.NET 10** (amended 2026-12-08: was .NET 8/9/10 — net8/9 only produced Pkcs TFM warnings and nothing tested them), latest stable C#, no Microsoft Office, no Word interop, no install-time system binary.

Two things FluentDocx is *not*:

- **Not an Aspose.Words equivalent.** DOM-level feature coverage is reachable; the long tail of Aspose's DOM surface is not. Aspose ships its own page-layout engine (its NuGet package pulls `SkiaSharp` to do this); since v7 Phase G FluentDocx ships the same kind of engine — the Skia layout engine draws the PDF the way Word shows the `.docx` — but the fidelity gap is narrower, not closed, and is stated rather than hidden.
- **A layout engine, but a young one.** The Skia path paginates, breaks pages and lays out tables (v7 Phase G); it is the PDF's source of truth now. Effort still goes first into the document object model and document operations.

---

## 2. Design principles

- **The in-memory document model is the source of truth.** Serializers consume it; they do not define it.
- **Run-based model.** A paragraph is a sequence of runs, each carrying text plus formatting. This is what lets template replacement work across runs fragmented into multiple `<w:r>` elements.
- **Stream-first I/O.** Operations accept and return `Stream`s where a stream is meaningful.
- **Clean boundary.** The public API never leaks Open XML SDK, PdfPig or SkiaSharp types. The document model is the public surface.
- **One assembly per genuine product.** An assembly boundary is earned by an independently versioned public contract that a different codebase compiles against — not by a plan's file list. This principle is why the layout is being collapsed (§4).

---

## 3. What exists today (verified 2026-12-06)

### 3.1 Core library — `FluentDocx`

| Area | Supported |
|---|---|
| **Structure** | paragraphs, headings (levels 1–9), section breaks, page orientation, watermarks; **per-section and document-global `PageSetup`** — orientation, page size, the four margins, the two chrome distances (fidelity Phase 3, 2026-12-13) |
| **Tables** | per-side borders (`WordBorderSide`), cell shading, column spans, vertical merge (`RowSpan`), repeat-header rows, per-cell configuration, explicit column widths, row height, cell margins, table style, alignment, autofit, per-cell width (v7 §D3.3/§D4.3) |
| **Rules** | `WordRule` — a horizontal rule at a weight and colour of its own, emitted as `w:pBdr` in `.docx` and as a line in `.pdf` |
| **Text & formatting** | bold, italic, size, font name, color, alignment, spacing — plus underline, strike, sub/superscript, highlight, character spacing, underline *styles* and the fourteen run decorations (v7 §D3.1/§D4.1) — per paragraph, per run, per cell, per style |
| **Lists** | bulleted and numbered; per-level indent and bullet glyphs in `.docx` (`WordListItem.IndentLevel`), one indent in the `.pdf` path |
| **Headers / footers** | document-global, with `PAGE` / `NUMPAGES` fields; **per-section chrome round-trips through `Load`** — a loaded `WordSection` carries its own page size, margins, chrome distances and header/footer content, honoured by the serializer and the PDF renderer (v7 Phase G task 11). **Authorable** through `PageSetup` (fidelity Phase 3, 2026-12-13): `document.PageSetup(p => …)` states the document-global setup, `document.AddSection(p => …)` states the section a break *ends*, and a section states only the sides that differ — an orientation stated turns a page size that contradicts it. A section a document was *loaded* with is editable by index — `document.PageSetup(1, s => s.Landscape())`; the sections are not exposed as objects, `WordSection` being internal. The loader reads `w:pgSz/@w:orient` back, so an orientation survives a round trip as a statement and not only as a size |
| **Images** | from path or bytes, optional width/height |
| **Hyperlinks** | text + URL; round-trips through `Load` (v7 §D4.5) |
| **Styles** | named styles applied per paragraph |
| **Properties** | author, title, subject, keywords, created, modified, category, comments (the OPC description), last-modified-by, revision, version (v7 §D4.4) |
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
| **Load** | `Load(path)`, `Load(stream)`, `LoadAsync(path)`; `LoadPdf(path)` / `LoadPdf(stream)` / `LoadPdfAsync(path)` — PDF → DOCX reconstruction (v7 §G.1). `Load(path)` / `LoadAsync(path)` route by extension: `.html`/`.htm` and `.md`/`.markdown` import (FR-25), `Load(stream)` stays `.docx` |
| **HTML / Markdown import** | `LoadHtml(path)` / `LoadHtml(stream)` / `FromHtml(html)`, `LoadMarkdown(path)` / `LoadMarkdown(stream)` / `FromMarkdown(markdown)` (FR-25). `Load*` takes a file or bytes, `From*` takes markup in hand. What the markup could not carry is recorded in `LoadIssues`; an image comes from a `data:` URI or a path beside the input file, and nothing is fetched |
| **Save** | `Save()`, `SaveAs(path)`, `SavePdf(path)` and async variants, routed by extension |
| **Output** | `.docx` and `.pdf` |
| **Determinism** | two saves of one document are byte-identical (SHA-256) — relationship ids, entry order, timestamps and the core-properties part are canonical (v7 §E.0) |
| **Conversion** | `ToHtml()` — standalone HTML5; `ToMarkdown()` — CommonMark/GFM (v7 §F); `ToImages()` — one PNG per page at one pixel per point (v7 §G.2). Semantic where the format allows, inline markers where it does not |
| **Fonts** | The package ships **Inter** (Regular / Bold / Italic / BoldItalic, SIL OFL 1.1) and resolves it ahead of the system's families, so a document naming it renders the same everywhere (v7 §G.4). `SkiaPdfExporter.Substitutions` reports what a render had to swap |

**Test state:** 1494 tests pass (1439 core + 55 CvStudio), 0 failures — measured 2026-12-17 on main after FR-25's slices 1–6 and the two reviews' fixes landed (183 of the core tests are the import suites: `HtmlToDocxTests`, `MarkdownToDocxTests`, `ImportMappingTests`, `ImportRoutingTests`). Line coverage 97.47% (`FluentDocx`) — measured the same run (gate ≥ 95%). Dependencies: `DocumentFormat.OpenXml` 3.5.1 + `SkiaSharp` 4.159.0 + `SkiaSharp.HarfBuzz` 4.159.0 + `System.Security.Cryptography.Pkcs` 11.0.0 + `PdfPig` 0.1.16 (v7 §G.1) + `AngleSharp` 1.11.1 + `Markdig` 1.6.0 (FR-25); `QuestPDF` removed in Phase G task 5. Engine strategies are configured **per document** through `EngineOptions` — not process-globally; FR-25's six methods take no `EngineOptions`, both parsers being internal with no parser type in a public signature.

**python-docx formatting parity (v7 §D3/§D4) and deterministic output (§E.0) landed.** D3 closed the run-, paragraph- and table-level formatting gaps the python-docx comparison measured; D4 closed the tail (underline *styles*, the fourteen run decorations, right indent, page-break-before, the line-spacing rule, cell width, table alignment, autofit, tab leaders, core properties) and fixed the loader hyperlink defect D3's comparison surfaced. E.0 — the prerequisite for signatures — makes two saves of one document byte-identical by SHA-256; building it surfaced a third churn source the original repro missed (the core-properties part is named with a random GUID), recorded in the v7 plan. The measured comparison is `docs/features-gap-python-docx.md`.

**Rules and per-side borders (v7 §D2.1) landed.** `WordRule` is a first-class element rather than a table with one side drawn, so a divider is the same thing in both outputs. Table borders are per-side: `Borders(WordBorderSide.Bottom, …)` draws one line, and a side the caller did not name is emitted as `w:val="nil"` — the ECMA-376 value for "no border" — because an omitted side would inherit from the table style instead. `Borders(style)` still draws all four edges plus the inside lines, and is now the same call as `Borders(WordBorderSide.All, style)`.

**Three schema defects the validator found while §D2.1 was being built.** Each was invisible to the round-trip tests, because the SDK and Word both tolerate output the schema rejects:

1. **Run properties were appended out of `CT_RPr` order** — `w:rFonts`, `w:b`, `w:i`, `w:color`, `w:sz` is a sequence, and the three places that build run properties appended them in three different orders, none of them the schema's. Every styled document the library wrote was one the validator rejects. `RunPropertyMapper.AppendRunFormatting` is the one place that builds them now.
2. **`w:jc` was emitted before `w:spacing`**, reversing their order in `CT_PPr`.
3. **A paragraph could be given two `w:pStyle` elements** — one from `HeadingLevel` and one from `StyleName`. `CT_PPr` allows exactly one; a named style now stands in for the one a heading level implies.

Each has a schema-validation test that fails without its fix.

**Layout** (v7 §A.2, §B.2, Phase G): `Model/` holds the elements and `DocumentModel`, the content owner; `Serialization/` holds the writers, the loader, the redactors and `DocumentOutput`, which routes a path to a writer; `Template/` holds `TokenReplacer` and `BatchRenderer`; `Operations/` (from v7 §C.2) holds the document operations and the converters; `Rendering/` (from v7 Phase G) holds the Skia layout engine — internal, `SKShaper` and friends stop at its boundary. `WordDocument` is the fluent builder over all of them and owns no state of its own beyond the model it accumulates into.

**Template blocks (v7 §D.2).** `ApplyTemplate(data)` binds by public property name, case-insensitive, innermost scope first — so `{{Label}}` inside `{{#each Rows}}` resolves against the item and falls back to the document's data. A block is **paragraph-level**: its opener and closer each sit on a paragraph of their own, and those marker paragraphs are consumed. A block whose opener and closer share one paragraph is *left as written* rather than half-expanded — the same rule as an unbound token, which stays visible instead of vanishing. Inline blocks are a later slice.

**DOM completion (v7 §C.1) landed two of its three items.** `WordContentControl` and `WordTableOfContents` are new element types, reachable through `AddElements([...])` and emitted by both serializers. The third — legacy form fields (`w:ffData`) — was **not** built: content controls are the ECMA-376 standard for fillable regions, and a second, deprecated path to the same capability would double the DOM surface for one job. Revisit if a consumer needs the compatibility path. Note also that `WordContentControl` models the *plain-text* control only; the typed variants (checkbox, drop-down, picture, date) each need their own property element and are additive when a consumer asks.

### 3.2 CV Studio — `FluentDocx.CvStudio`

A genuinely separate product with its own domain model: `CvTemplateEngine.RenderAsDocument` (4 overloads), `FluentCvBuilder`, `CvDataModel`, `CvTheme`, `CvLayoutPreset`, `CvSpacing`, `CvAvatarFit`, proficiency indicators (bar / dot / pill), and layout blocks for summary, experience, education, skills, languages, projects, certifications and avatar.

**Seven** built-in themes — `Navy`, `Charcoal`, `SageTeal`, `CoralTerracotta`, `ExecutiveBlue`, `Minimalist`, `ReferenceTemplate` — plus `CvThemes.Custom(...)`.

*Fixed 2026-12-06 (v7 §C.3).* `ResolveRenderer` mapped only `CvLayoutPreset.ReferenceTemplate` to a renderer; the other five presets fell through to an error instructing the user to call `FluentCvBuilder.AddRenderer()` — **a method that did not exist**, and `ILayoutRenderer` is internal, so no consumer could have registered a renderer either. The five unimplemented presets (`Executive`, `SidebarLeft`, `SidebarRight`, `Compact`, `Classic`) are removed from the enum rather than left as surface that only produces a misleading error. Adding an archetype back is additive, and it arrives with its renderer.

*Added 2026-12-06 (v7 §D2.2, §D2.5).* Two layouts arrived with the two presets that reach them:

| Preset | Layout | What it is |
|---|---|---|
| `SectionedTemplate` | `SectionedTemplateLayout` | Reproduces the supplied "Benjamin Leroy" template: a centred name whose first name is tracked and bold and whose last name is plain, one table carrying the profile, contact and formation blocks with per-cell rules, and the rest in flow |
| `TimelineTemplate` | `TimelineTemplateLayout` | The name beside the contact details, a full-width summary, and a two-column body whose entries are marked with timeline dots |

Both take their **section labels from data** (`CvSectionLabels`, set through
`FluentCvBuilder.SectionLabels`) rather than hardcoding them, which is what makes a CV in
another language producible at all. Both emit a section header **once per section** rather
than once per entry, and neither lets a missing label cost the caller their content: a
section renders when it has content, and its header follows only when a label was given.

`CvText` holds the text and measurement helpers the two share.

**What these layouts do not reproduce.** The sectioned layout matches the supplied template's
structure and typography — measured by unpacking both files and counting: one table, five
rows, nine cells, one `gridSpan` cell, Calibri at 26 / 15 / 11 / 10 pt, and the same two name
runs. What it cannot match is the template's five anchored DrawingML groups (its vertical
rules) and its fourteen tab stops: the engine is a flow model with no coordinates and no tab
stops. The timeline layout is further from its template, which places its whole design on one
anchored group spanning the page — 120 shapes, 80 text boxes and 40 vector paths, every one
at a coordinate. See §D2.4 and §D2.6 of the v7 plan.

**Two engine capabilities these layouts required,** both added rather than worked around:
`WordCell.Borders(WordBorderSide, …)` draws a border on one side of a cell — `CellBorder`
alone drew the same border on all four — and `WordParagraph.FromRuns(…)` builds a paragraph
with more than one run, which nothing public could do because `WordRun` is internal.

---

## 4. Assembly layout

### 4.1 Was 9 projects, 4 of which were dead or broken — collapsed 2026-12-06

| Project | State |
|---|---|
| `FluentDocx` | **Live.** The product |
| `FluentDocx.Tests` | **Live.** 679 tests |
| `FluentDocx.CvStudio` | **Live.** Separate product |
| `FluentDocx.CvStudio.Tests` | **Live.** 46 tests |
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

Inside `FluentDocx`, the folders are `Model/`, `Serialization/`, `Template/`, `Operations/` (from v7 §C.2) and `Rendering/` (from v7 Phase G — the internal Skia engine). `WordDocument` no longer holds the template engine or the I/O routing — those are `Template/` (`TokenReplacer`, `TemplateEngine`, `TemplateScope`, `BatchRenderer`) and `Serialization/DocumentOutput`.

`FluentDocx.Conversion` was kept out of the collapse as a *later* assembly — **resolved 2026-12-12 (v7 §G.1): no such assembly was created.** Conversion features live in the core library: `SkiaSharp` was already there (the leanness rationale was spent), `PdfPig` has zero transitive dependencies, and the clean boundary holds the same way it holds for the HTML/Markdown converters — the input types stop at the `IPdfImporter` seam (public contract) with the internal `PdfPigImporter` behind it, so no `PdfPig` type appears in a public signature. The enlarged shipped package is the accepted cost, recorded in the plan's §2.

---

## 5. Dependencies

Amended 2026-12-06 in `CLAUDE.md`; amended again 2026-12-09 (QuestPDF removed), 2026-12-11 (HarfBuzz companions added) and 2026-12-12 (`PdfPig` moved from test-only to in use, v7 §G.1). The previous rule — "OpenXml + QuestPDF, nothing else" — made digital signatures, PDF→DOCX and DOCX→Image unbuildable. Each addition is tied to the feature that requires it.

| Package | License | Enables | Status |
|---|---|---|---|
| `DocumentFormat.OpenXml` | MIT | `.docx` read/write | **in use**, 3.5.1 |
| `SkiaSharp` | MIT | `.pdf` export (Skia layout engine) + `.docx` → image | **in use**, 4.159.0 |
| `SkiaSharp.HarfBuzz` | MIT | `.pdf` export — shaping-aware measurement and draw | **in use**, 4.159.0 (v7 Phase G task 10) |
| `HarfBuzzSharp` | MIT | the shaping engine — transitive via `SkiaSharp.HarfBuzz` | **ships**, 15.0.0.100 |
| `System.Security.Cryptography.Pkcs` | MIT, Microsoft first-party | digital signatures — `SignedCms` signs and verifies CMS/PKCS#7 | **in use**, 11.0.0 (v7 §E) |
| `PdfPig` | Apache-2.0 | PDF → `.docx` reconstruction (`LoadPdf`, v7 §G.1); also test-only PDF reading in the validation suite | **in use** (core), 0.1.16 — pinned, pre-1.0 |
| `AngleSharp` | MIT | HTML → `.docx` import (FR-25) | **in use** (core), 1.11.1 |
| `Markdig` | MIT | Markdown → `.docx` import (FR-25) | **in use** (core), 1.6.0 |
| `Bogus` | MIT | fake CV data for CvStudio tests | **test-only**, 35.6.5 |
| ~~`QuestPDF`~~ | — | was `.pdf` export | **removed** 2026-12-09 (Phase G task 5) |
| `BenchmarkDotNet` | MIT | benchmarks | permitted, test-only |

`SkiaSharp` ships platform-native assets inside its NuGet packages rather than requiring an installed binary. That is an accepted, documented deviation — Aspose.Words takes the same approach.

---

## 6. Planned work

Ordered by what the library is *for*. Full detail in `docs/superpowers/plans/`.

1. **Collapse the solution** — ✅ done. The four dead assemblies are deleted and `FluentDocx` is restructured into `Model/`, `Serialization/` and `Template/`; `Operations/` arrives with the document-operations step.
2. **Template engine** — ✅ done. Loops and conditionals (§D.2), content controls round-tripping through `Load` (§D.3) and schema extraction (§D.4).
3. **DOM completion** — ✅ mostly done (§C.1): table of contents and content controls landed; legacy form fields were declined — see the note under §3.1.
4. **Document operations** — ✅ mostly done. Split, compare and tracked changes are built; merge moved into `Operations/`. Redaction's strategies stay in `Serialization/` — see the note under §3.1.
5. **CV template fidelity** — ✅ built (§D2), inserted before signatures at the product owner's request. Per-side borders and a rule primitive (§D2.1), the CvStudio layout for the supplied "Benjamin Leroy" template (§D2.2) and the layout for the supplied "Alexandre Richard" template (§D2.5) are all done — CvStudio produces both. Bundling a font (§D2.3) landed as §G.4 of the v7 plan on 2026-12-13 — the package ships Inter, resolved ahead of the system's families. The themes were **not** re-pointed: `CvTheme.Create` already defaults to Inter, and moving Navy off Garamond or Charcoal off Merriweather is a visual decision about someone else's design. Absolute positioning is recorded as declined (§D2.4): the second supplied template is one anchored group holding 120 shapes, 80 text boxes and 40 vector paths, which this engine cannot express. What §D2.5 offers instead is the same design in flow, not the same file.
6. **Conversion** — ◑ partial. DOCX → HTML and DOCX → Markdown are built (§F): `WordDocument.ToHtml()` / `ToMarkdown()`, no new dependency, 14 tests. HTML → DOCX and Markdown → DOCX are **built** (FR-25, 2026-12-17): `LoadHtml` / `FromHtml` / `LoadMarkdown` / `FromMarkdown`, `Load` routing by extension, `AngleSharp` and `Markdig` behind internal importers. `ToHtml()` → `FromHtml` → `ToHtml()` is byte-identical; the import's *rendered* layout drifts from the source's because `HtmlConverter` states no paragraph spacing, no page geometry, no table borders and no column widths, and never nests a list — every cause outbound. A nested table travels as the cell's own element on the way in; the DOCX **loader** flattens it into the cell's text on the way back, which is a loader gap and not an import one. PDF → DOCX is **built** (§G.1, 2026-12-12–13): `WordDocument.LoadPdf(path)` / `LoadPdf(stream)` reconstructs the model from per-glyph geometry via `PdfPig` — text, sizes, fonts, images at their placement, page size and orientation per page (a size change ends the section before it with a break). It is a reconstruction, not a round-trip: same-size paragraphs merge, ruled tables recover through rule detection (a borderless table carries no evidence and stays plain text), bold and italic are read from the font details (underline is not — a PDF draws it as a path, not a flag), margins default. Hyperlinks recover from link annotations onto their runs, lists from bullet/number glyph detection, headings from a size-above-body heuristic, and 90°/270°-rotated text as text — the rotation itself is not representable in the model; upside-down and diagonal text stays skipped, recorded (2026-12-13). Every §G.1 slice has landed — tables (rule detection) the last of the first wave, 2026-12-13; bullet levels from their indent (and the letter `o` guarded against wrapped prose) followed, 2026-12-14.
7. **Signatures** — ✅ built (§E). `DocumentSignature.Sign`/`Verify` produce and check a detached CMS/PKCS#7 message (SHA-256) over the package bytes, via `System.Security.Cryptography.Pkcs` 11.0.0. Because §E.0 makes two saves byte-identical, a signature made over one save verifies against any other save of the same logical document. XAdES / OOXML-strict remains out of scope.
8. **DOCX → image** — ✅ built (§G.2, 2026-12-13). `WordDocument.ToImages()` rasterises the PDF engine's own pages through `SkiaSharp` — one PNG per page, at one pixel per point, so an A4 page is 595×842. The composition is shared with the PDF exporter (`SkiaPdfExporter.Compose`), so a page and its PDF cannot disagree about where the text goes. Resolution and format are not parameters yet — recorded as a limitation, not an oversight.
9. **Bundled fonts** — ✅ built (§G.4, 2026-12-13). The package ships **Inter** in four static weights under `FluentDocx/Fonts/`, embedded as resources with its SIL OFL 1.1 text and copyright notice beside them. SkiaSharp 4.159 exposes no font-registration API, so `BundledFonts` is consulted *ahead* of `SKFontManager.Default.MatchFamily` rather than registered with it, and the family is read off the face instead of from the file name. A family the package does not ship is substituted exactly as before — `SkiaPdfExporter.Substitutions` reports it rather than raising, which is what the plan's "raise" item would have broken.
10. **Quality** — integration tests, benchmarks.

Open by decision, not scheduled: the **font-metrics residue** between the Skia PDF engine and
Word (Phase G §23 — Skia's metrics are the font's `hhea` box; Word's offset is not derivable
from any font table the faces carry). Closing it needs a per-face line-metrics table
maintained against Word's renderings — a plan of its own, not a task inside Phase G.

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