# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## State

Build from zero, green on net10 (amended 2026-12-08: net8/9 dropped — they only produced Pkcs TFM warnings and nothing tests them). The v7 plan (phases A–G) is complete and merged on main (2026-12-12). The library covers: paragraphs, headings (1–9), tables (per-side borders, cell shading, col/row span, repeat header, cell config, margins, alignment, autofit), run- and paragraph-level formatting (bold / italic / size / font name / color / alignment / spacing, underline + underline styles, strike, super/subscript, highlight, character spacing, the fourteen run decorations — the python-docx parity set), rules, watermarks, document-global **and per-section** headers & footers with PAGE/NUMPAGES fields, section breaks with per-section geometry and chrome, images, hyperlinks (body-level and run-level), bulleted & numbered lists, named styles, document properties (the full OPC core-properties set), fields, bookmarks, footnotes/endnotes, comments, content controls, table of contents, tracked changes, template token replace + `{{#each}}`/`{{#if}}` blocks + schema inspection, multi-document merge, split by section, compare, redaction, deterministic serialisation, CMS/PKCS#7 signatures, HTML/Markdown conversion, and the Skia PDF layout engine — across both `.docx` and `.pdf`. Suite: 1111 + 57 tests green on main (measured 2026-12-12); line coverage 97.5% (last measured 2026-12-12, Phase G §19; gate ≥ 95%). On `feature/g1-pdf-to-docx` (v7 §G.1): **PDF → DOCX slice 1 built** — `WordDocument.LoadPdf(path)` / `LoadPdf(stream)`, public `IPdfImporter` seam with the internal `PdfPigImporter` (PdfPig) behind it; suite 1130 + 57 green, line coverage 96.57% (measured 2026-12-12). Reconstruction, not round-trip: same-size paragraphs merge (lists/headings/rotated 90°/270° text/ruled tables recovered since — glyph detection, a size heuristic, X-banding, rule detection; upside-down and diagonal text stay skipped, borderless tables stay text), bold/italic read from font details (underline unread — a path op, not a flag), margins default, page size/orientation per page (size changes → section breaks); images recovered at placement. On the same branch, the **fidelity round-trip plan** fixes DOCX round-trip loss: Phase 1 (package parts preserved verbatim) + Phase 2 slices 1–2 (numbering preservation; run `szCs`/`lang` + paragraph/list-mark props, per-cell margins, table indent) built, and the PDF → DOCX **hyperlinks** (link annotations recover onto their runs), **lists** (bullet/number glyph detection), **headings** (size-above-body heuristic), **async** (`LoadPdfAsync`), **per-page sections** (a size change ends the group with a break; the document-global is the last page's), **rotated text** (90°/270° recover as text; upside-down and diagonal stay skipped, recorded) and **tables** (rule detection through `Page.Paths` — a thin long rectangle is a rule; borderless tables stay text, recorded) slices landed; suite 1194 + 57 green, line coverage 96.48% (measured 2026-12-13). **Every §G.1 slice has landed.** The fidelity plan's **Phase 3** landed too (2026-12-13): a public `PageSetup` surface — `PageSetup(p => …)` states the document-global setup, `AddSection(p => …)` states the section a break *ends*, `PageSetup(index, p => …)` states one section of a document that already exists (a loaded one included) — orientation, page size, the four margins, the two chrome distances; an orientation stated turns a size that contradicts it, in both engines, and an unstated one turns nothing. The loader reads `w:pgSz/@w:orient`, and `Landscape()` / `Portrait()` route through `PageSetup` so they turn a stated size too — `Portrait()` on a loaded landscape page used to do nothing. **Open — deferred to last (decision 2026-12-13):** layout still drifts from the original in Word — PDF export shows a small difference at page 12, the DOCX round trip a much larger one; retry later, perhaps with a new idea. Phase 2 (rest) waits on that retry. **The retry began 2026-12-13** with a structural diff of a real CV's round trip rather than another guess, and the first slice it found is built: a list Word writes *through a style* states its numbering, its spacing and its indent in that style, and `WordListItem` carried no `StyleName` — so the round trip wrote no `w:pStyle` at all and a CV's 23 bullet paragraphs came back unstyled, reflowing in Word although its numbering part came back verbatim. `WordListItem.StyleName` is public, read at load and written back whatever the numbering branch says; the synthesised `ListParagraph` still appears only for a document built here. The same diff cleared the run layer — bold, colour, underline and `rFonts` survive almost intact. **Slice 4 (2026-12-14) corrected the table reading and found the real one:** a census counts occurrences and cannot see a *value*, so re-run over the values it showed `w:tblW` (all `type="auto"`), cell `w:shd` (six of seven `fill="auto"`) and `w:tcBorders/*/w:space` (all `0`) are no-ops on this CV, and `w:tblLook` is inert because the tables reference no `w:tblStyle`. The one real difference was `<w:cols w:space="708"/>` against a hardcoded `720` — the **default tab stop**, which moves every implicit tab in the section and can push a tabbed line past its wrap threshold. `WordSection.TabStopDistancePt` / `DocumentModel.TabStopDistancePt` carry it, read at load and written section-over-document-over Word's half inch, invariantly. Still unimplemented and *not* layout: `w:bCs`/`w:iCs` (×111/×7), the paragraph mark's own `w:color`/`w:u`, and `w:br/@type="page"` (×2) which the loader recovers as `pageBreakBefore`. **§G.2 landed 2026-12-13:** `WordDocument.ToImages()` — the PDF engine's own pages rasterised, one PNG per page, composition extracted from `SkiaPdfExporter.Export` into `SkiaPdfExporter.Compose` so the two renderers share one layout; one pixel per point, no resolution parameter (recorded as a limitation). **§G.4 landed the same day:** the package ships Inter, resolved ahead of the system's families so a document naming it renders the same everywhere; `SkiaPdfExporter.Substitutions` reports what a render had to swap. Suite 1218 + 57 green, line coverage 96.51% (measured 2026-12-14). **Slice 5 (2026-12-14) found a text loss the structural diffs could not see:** comparing the round trip's *characters* against the source's showed 18 non-breaking spaces destroyed — `string.Trim()` takes U+00A0 because `char.IsWhiteSpace` says so, while XML's whitespace is `#x20`/`#x9`/`#xA`/`#xD` and nothing else. Words were glued together on the page (`gRPCretenu`, `«SMSAvenue»`). `ReadWordText` now strips those four and no others; the CV's differing paragraphs went 18 → 2, the two left being page breaks recovered as `pageBreakBefore`, which is equivalent. Suite 1219 + 57 green. **Slice 6 (2026-12-14) closed the rest:** the paragraph mark's `w:rPr` is a full run-property block and the loader read four properties out of it, dropping the pilcrow's weight (×75), colour (×435) and underline (×31); `w:bCs`/`w:iCs` were unread at run level too (×108). All travel now — `WordRun.BoldComplexScript`/`ItalicComplexScript` and `WordParagraph.Mark*` are public, `WordListItem` carries the same internally — and both mark writers now call `RunPropertyMapper.AppendRunFormatting` instead of hand-rolling the schema's order for four properties. Re-measuring the CV: the mark's census came back identical, the run-level one lost nothing. Suite 1223 + 57 green, line coverage 96.66%. **Slice 7 (2026-12-14) is the PDF → DOCX layout**, measured the way the user proposed — export the pages as images, import, export again, and look: a size change is *not* the only paragraph boundary a PDF evidences, the **gap** is. The CV's body is one size all the way down and its own exported PDF measures a 12.65 pt pitch with blank paragraphs at exactly twice it, so `LinePitchOf` takes the page's modal same-size line gap and a gap beyond `1.5 ×` it ends the paragraph; the CV's reconstructed paragraphs went 140 → 244 of the source's 441. The other half was pagination: a PDF page is a page, and stating nothing let the reconstruction's own reflow run the rest of the document onto the page the source ended, so **every page after the first now ends the group with a section break**. That exposed a real latent defect the two-section tests had been passing by coincidence — `BlockLayout.LayoutRange` returned the whole accumulated block list while its caller appended it to the blocks it already held, so a document of *n* sections composed *n²* pages (the CV's thirteen came back as sixty-six, each section re-rendering the ones above it); it now returns the blocks the call added. `~/Downloads/tmp` holds the artifacts the measurement reads — `cv_docx_from_docx`, `cv_pdf_from_docx`, `cv_html_from_docx`, `cv_docx_from_pdf` and `images/from_docx` / `images/from_pdf`. Suite 1227 + 57 green, line coverage 97.28%. **Slice 8 (2026-12-14) closed the spacing the import invented**, found by rendering the *written* `.docx` back through the loader rather than trusting the in-memory model — a picture of the file, not of the object. The measured source states no paragraph spacing anywhere (`Normal` is a bare `<w:name/>`, `<w:pPrDefault/>` is empty, five paragraphs in 441 state a `w:line`), while our own `DefaultTemplate` puts `w:after="200" w:line="276"` in its `docDefaults` — right for a document created here, wrong for one imported from a PDF, and `DefaultTemplate.StylesXmlWith`'s own rule is that a *created* model keeps the template's. The importer is such a model, so it now states the one thing the page evidences: `Model.Defaults = new DocumentDefaults(0, 0, null, null, null)`. The line pitch and the face stay unstated on purpose — a 12.65 pt pitch is what *this* engine drew, not what the source said. The import's written file went 16 → **13** pages, matching the source; the per-paragraph statements that shape was tried in first are gone, one document-level statement replacing 244. `images/from_docx_current` is the comparison folder: the written import rendered back, against `images/from_docx` as the reference. Suite 1228 + 57 green, line coverage 97.62%.

Design docs are the source of truth under `docs/superpowers/`:
v1: `2026-11-20-fluentdocx-design.md`, v2 slice 1:
`2026-11-22-fluentdocx-v2-headers-footers-design.md`,
v7: `2026-12-06-fluentdocx-v7-plan.md`,
v7 Phase G (the Skia PDF engine): `2026-12-07-fluentdocx-v7-phase-g-skia-pdf-engine.md` — the slice record, the eyeball comparisons, and the font-metrics residue (§23: Skia's font metrics against Word's, confirmed unbounded — a per-face line-metrics table effort, open by decision) live there.
v7 §G.1 (PDF → DOCX): `2026-12-12-fluentdocx-v7-g1-pdf-to-docx.md` — placement (core, no Conversion assembly), the PdfPig API facts verified against 0.1.16, the reconstruction algorithm, the §9 calibration measurements, and the task record.
Fidelity round trip: `2026-12-12-fluentdocx-fidelity-roundtrip.md` — the DOCX round-trip loss defect (CV drift), preservation + enrichment phases, and the deferred layout-drift decision. **§G.4 (bundling a font) landed 2026-12-13** — the package ships Inter. Every §G.1 slice has landed (tables — rule detection — the last, 2026-12-13), the fidelity plan's Phase 3 — the `PageSetup` authoring API — landed 2026-12-13, **§G.2 (DOCX → image) landed the same day**, and with §G.4 nothing in the v7 plan's open list is left but the deferred layout-drift retry.

## Goal

FluentDocx: a modern, fluent .NET library to create and manipulate Word `.docx` files with no
Microsoft Office dependency, plus PDF export. Targets .NET 10 (amended 2026-12-08: was .NET 8/9/10).

## Hard constraints (do not violate)

- **Independent**: no paid NuGet package, no external system binary (no LibreOffice/`soffice`, no Word/COM). This is unchanged and is *not* relaxed by the table below.
- **Allowed deps** — amended 2026-12-06; **amended again 2026-12-09 (v7 Phase G task 5): `QuestPDF` removed**, the Skia layout engine took `.pdf` export over; **amended again 2026-12-11 (v7 Phase G task 10): `SkiaSharp.HarfBuzz` + `HarfBuzzSharp` added** for shaping-aware text measurement and draw — the same HarfBuzz engine Aspose.Words bundles behind its layout seam (Aspose hides it inside its own binary; in .NET it arrives via these two official companion packages). The earlier rule was "OpenXml + QuestPDF, nothing else", which made digital signatures, PDF→DOCX and DOCX→Image unbuildable. Each addition below is tied to the feature that requires it and is free under a permissive license. **Nothing else may be added without amending this table.**

  | Package | License | Version verified | Enables |
  |---|---|---|---|
  | `DocumentFormat.OpenXml` | MIT | 3.5.1 | `.docx` read/write |
  | `System.Security.Cryptography.Pkcs` | MIT (Microsoft, first-party) | 11.0.0 | digital signatures — `SignedCms` signs and verifies CMS/PKCS#7 |
  | `PdfPig` | Apache-2.0 | 0.1.16 | PDF → `.docx` — text, per-glyph geometry, images; **in use in core** since v7 §G.1 (2026-12-12): `IPdfImporter` (public seam) with the internal `PdfPigImporter` behind it — no PdfPig type in a public signature, plus test-only PDF reading in the validation suite. Pinned: pre-1.0 |
  | `SkiaSharp` | MIT | 4.159.0 | `.pdf` export (the Skia layout engine) + `.docx` → image rasterization |
  | `SkiaSharp.HarfBuzz` | MIT | 4.159.0 | `.pdf` export — shaping-aware measurement and draw (kerning/ligatures enter the advance); the official SkiaSharp companion, exact version match |
  | `HarfBuzzSharp` | MIT | 15.0.0.100 | the shaping engine itself — transitive via `SkiaSharp.HarfBuzz`, listed because it ships |
  | `BenchmarkDotNet` | MIT | — | benchmarks; **test-only**, never referenced by a shipped assembly |
  | `Bogus` | MIT | 35.6.5 | fake CV data for CvStudio tests; **test-only**, never referenced by a shipped assembly |
  | ~~`QuestPDF`~~ | — | removed 2026-12-09 | was `.pdf` export; replaced by `SkiaSharp` in v7 Phase G task 5 |

- **Clean boundary**: the public API must never leak Open XML SDK, PdfPig, SkiaSharp or SkiaSharp.HarfBuzz types (`SKShaper` and friends stop at `Rendering/`, which is internal). The in-memory document model is the public surface. Extended 2026-12-06 to cover the new dependencies — a converter's input types must not appear in signatures either.
- "Zero binary" means no *install-time* system binary. **`SkiaSharp` is an accepted exception**: it ships platform-native assets (`SkiaSharp.NativeAssets.macOS`, `.Win32`, `.Linux`, …) *inside* NuGet packages rather than requiring a separately installed binary. This is the same approach Aspose.Words takes — its NuGet package pulls `SkiaSharp` ≥ 4.152.1. The trade-off is accepted knowingly: the output becomes platform-specific and the package larger.
- **Fonts (v7 §G.4, 2026-12-13).** The package ships **Inter** — four static TTFs (Regular / Bold / Italic / BoldItalic, ~1.7 MB) under `FluentDocx/Fonts/`, embedded as resources, with its SIL Open Font License 1.1 text and copyright notice beside them. Inter is free to redistribute; Microsoft's own faces are not and are never bundled. A family the package ships resolves **before** the system's, so a document naming it renders the same wherever it runs; a family it does not ship is still substituted, and `SkiaPdfExporter.Substitutions` reports what was swapped. SkiaSharp 4.159 has **no font-registration API** (`SKFontManager` exposes no `RegisterAssembly`), so the bundle is consulted ahead of `SKFontManager.Default.MatchFamily` rather than registered with it — that is why `BundledFonts` exists and why the family is read off the face instead of from the file name. **A bundled font is not a package**, so the allowed-deps table above is untouched; the permission to ship one as a package resource comes from the v1 plan's "zero binary" clause, not from this file.
- **Dependency placement is a plan decision, not a constraint.** The table above governs what is *permitted*; which assembly each package lands in is decided by the plan. **Resolved 2026-12-12 (v7 §G.1 plan): conversion features live in the core library** — `SkiaSharp` was already there (the sibling-assembly leanness rationale was spent), `PdfPig` has zero transitive dependencies, and the clean boundary holds via the `IPdfImporter` seam (public contract, internal PdfPig implementation). The tension note above (Phase A's 5 projects, enlarged shipped package) is recorded in the plan's §2; no `FluentDocx.Conversion` assembly was created.

## Architecture

The **in-memory document model is the source of truth**. Two serializers consume it:

- `IDocxSerializer` → `DocumentFormat.OpenXml` → `.docx`
- `IPdfExporter` → `SkiaSharp` (the Skia layout engine) → `.pdf`

`WordDocument` is the fluent entry point and returns `this` (chainable). The model is **run-based**
(a paragraph is a sequence of runs, each carrying text + formatting) so the template engine
(`Replace("{{key}}")`) handles fragmented runs across multiple `<w:r>` elements.

The element hierarchy: `WordDocument` → `List<WordElement>` where each element is one of:
`WordParagraph`, `WordTable`, `WordImage`, `WordHyperlink`, `WordListItem`, `WordRule`,
`WordField`, `WordBookmark`, `WordComment`, `WordContentControl`, `WordFootnote`,
`WordEndnote`, `WordRevision`, `WordTableOfContents`, `WordSection` (internal — reached via
`AddSection()` and the loader). Tables contain `WordRow`s; rows contain `WordCell`s. All
support polymorphic `ApplyTo(target)` for clone-based merge and `Accept(visitor, container)`
for rendering. Headers/footers carry `WordPageContent` (internal), built through the
`Header(...)`/`Footer(...)` fluent builders.

## Public API surface (reference)

| Category | Methods / Types |
|---|---|
| **Create** | `WordDocument.Create()`, `WordDocument.Create(path)`, both with an `EngineOptions` overload |
| **Load** | `WordDocument.Load(path)`, `WordDocument.Load(stream)`, `WordDocument.LoadAsync(path)` — loads an existing `.docx` into the model; all with an `EngineOptions` overload |
| **Merge** | `WordDocument.Merge(paths...)` — merges multiple `.docx` files; `MergeAsync(paths...)` — async variant; `Append(other)` — appends another document's elements |
| **Orientation** | `Landscape()`, `Portrait()` |
| **Watermark** | `SetWatermark(text, color?, fontSize?)`, `ClearWatermark()` |
| **Headings** | `AddHeading(text, level)` |
| **Paragraphs** | `AddParagraph(text)`, `AddParagraph(p => {…})`, `AddParagraph(r => r.Bold().Text("…"))` |
| **Tables** | `AddTable(t => { t.AddRow(…).AddRow(…).ColumnWidths(…).Borders(…).RepeatHeader(); })` |
| **Rows / Cells** | `row.AddCell(text)`, `row.AddCell(c => c.Bold = true)` |
| **Rules** | `AddRule()`, `AddRule(weight, color?)`, `AddRule(r => {…})` |
| **Header / Footer** | `Header(h => h.AlignCenter().Text("…").PageNumber())`, `Footer(…)` |
| **Section** | `AddSection()` — new section on a fresh page; `AddSection(p => …)` states the setup of the section the break *ends*; a loaded `WordSection` carries its own geometry, orientation, chrome distances and header/footer content (round-trip) |
| **Page setup** | `PageSetup(p => …)` — the document-global setup; `PageSetup(index, p => …)` — one section of a document that already exists, zero-based, the last index (the break count) being the document-global statement. `p.Landscape()` / `p.Portrait()` / `p.PageSize(widthPt, heightPt)` / `p.Margins(top, bottom, left, right)` / `p.HeaderDistance(pt)` / `p.FooterDistance(pt)`. A side not stated is not written |
| **Images** | `AddImage(path)`, `AddImage(bytes, format)` with optional width/height |
| **Hyperlinks** | `AddHyperlink(text, url)`; run-level `r.Hyperlink(url)` — serialized as a `w:hyperlink` around the run |
| **Lists** | `AddBullet(text)`, `AddNumber(text)`, `AddBullet(item => {…})` |
| **Notes / Comments** | `AddFootnote(text)`, `AddEndnote(text)`, `AddComment(text)`, `AddComment(c => {…})` |
| **Extended elements** | `AddElements([...])` — `WordField`, `WordBookmark`, `WordContentControl`, `WordTableOfContents`, `WordRevision` |
| **Styles** | `Style(name, s => { s.Bold = true; … })` + `p.StyleName = "name"` |
| **Properties** | `Properties(p => { p.Author = "…"; … })`, `PropertiesModel` |
| **Template** | `Replace(key, value)`, `ApplyTemplate(data)`, `InspectTemplate()`, `Merge<T>(records, fill, outputPath, ext)` — `MergeAsync<T>` (async batch) |
| **Operations** | `SplitBySection()`, `CompareWith(other)`, `AcceptTrackedChanges()`, `RejectTrackedChanges()` |
| **Signatures** | `DocumentSignature.Sign`/`Verify` (bytes), `SignFile`/`VerifyFile` (paths) — detached CMS/PKCS#7 |
| **Conversion** | `ToHtml()`, `ToMarkdown()`, `ToImages()` — one PNG per page, at one pixel per point |
| **Redact** | `Redact(selector)` — redacts text matching the selector function |
| **Save** | `Save()`, `SaveAs(path)`, `SavePdf(path)` — route by extension, sync |
| **SaveAsync** | `SaveAsync()`, `SaveAsAsync(path)`, `SavePdfAsync(path)` — same as sync but returns `Task` |
| **Engine options** | `EngineOptions` record (`init`-only): `Docx`, `Pdf`, `DocxLoader`, `PdfImporter`, `Redactor` seams, per document |

## Quality Gate

- **Test coverage ≥ 95%** — every new feature (unit tests + integration tests) must push total coverage to at least 95%. This is a hard rule: before any commit that introduces or modifies code, run `dotnet test --collect:"XPlat Code Coverage"` (coverlet.collector's only registered friendly name; `--collect:"Coverage"` finds no collector and silently collects nothing). Reports land in `<TestProject>/TestResults/<guid>/coverage.cobertura.xml`. If the reported line/branch coverage is below 95%, the commit is not ready. No exceptions.
- Every public API method must have at least one unit test exercising its direct path.
- Integration tests must verify both `.docx` (XML inspection) and `.pdf` (smoke test) outputs.
- All tests must pass after every task: `dotnet test`.

## Workflow

- Build: `dotnet build` (net10 only)
- Test all: `dotnet test`
- Single test: `dotnet test --filter "FullyQualifiedName~NameOfTest"`
- Run sample: `dotnet run --project FluentDocx.Samples`
- Guard deps: `dotnet list package --project FluentDocx/FluentDocx.csproj` must show only packages from the **Allowed deps** table above. As of 2026-12-12 the core library carries `DocumentFormat.OpenXml` + `SkiaSharp` + `SkiaSharp.HarfBuzz` + `System.Security.Cryptography.Pkcs` + `PdfPig` (v7 §G.1); `Bogus` is test-only (CvStudio tests fake data with Bogus), and `BenchmarkDotNet` is permitted but not yet added.

## Sample project coverage note

The `FluentDocx.Samples` project demonstrates the **whole public surface** from another
assembly with no `InternalsVisibleTo` — the portability proof (heading levels 1–9, paragraph
and run formatting, tables, header/footer, sections, images, hyperlinks, lists, rules,
watermarks, notes/comments, extended elements, styles, properties, templates, operations,
signatures, conversion, saves). Artifacts land in `samples-output/`. For full usage patterns
see the README.md or the model classes under `FluentDocx/Model/`.
