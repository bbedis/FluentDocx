# FluentDocx v7 §G.1 — PDF → DOCX

**Plan date:** 2026-12-12 · **Branch:** `feature/g1-pdf-to-docx` · **Predecessor:**
`2026-12-07-fluentdocx-v7-phase-g-skia-pdf-engine.md` (§G.1 named the slice; this plan scopes it)

---

## 1. The objective, stated precisely

Read a `.pdf` with `PdfPig` and **reconstruct** an in-memory `WordDocument` from the per-glyph
geometry, then let the existing serializer write it as `.docx`. The public surface is
`WordDocument.LoadPdf(path)` / `LoadPdf(stream)` — it returns the model like every `Load` does;
no PdfPig type appears in any signature.

**The limitation, stated plainly (v7 §G.1 already says it):** PdfPig yields geometry, not
layout semantics. This produces a *reconstruction from text positions*, not a faithful
round-trip. Aspose publishes no fidelity statement for its own conversion path, so the gap
size is unknown on either side. **Fidelity is reported, not promised.** `PdfPig` is pre-1.0 —
its docs warn minor releases may change the API without warning; version 0.1.16 is pinned in
the allowed-deps table and stays pinned.

## 2. The placement decision — core assembly

CLAUDE.md flagged this as unresolved: *"Whether conversion features live in the core library or
beside it is unresolved."* This plan decides: **`PdfPig` lands in the core `FluentDocx`
assembly.** Reasons, in order of weight:

1. **The sibling-assembly rationale is dead.** `docs/features.md` §4.2 reserved a
   `FluentDocx.Conversion` project so that *"consumers who only write `.docx` never download
   platform-native rasterizer assets"* — but v7 Phase G task 5 already put `SkiaSharp` (the
   heavy, platform-native dep) in core. The package is platform-specific and large whether or
   not PdfPig joins it; a sixth project would buy no leanness that Phase G did not spend.
2. **`PdfPig` 0.1.16 has zero transitive dependencies** — verified with
   `dotnet list package --include-transitive`: the only line is `PdfPig` itself.
3. **The clean boundary holds either way.** The converter is `internal` (the
   `HtmlConverter`/`MarkdownConverter` precedent); `LoadPdf` returns `WordDocument`;
   `PublicBoundaryTests` keeps asserting no PdfPig type leaks.
4. **No new project, no new boundary** to wire through tests and Samples.

Counter-consideration, recorded: a pre-1.0 dependency inside the shipped package. Mitigated by
the pin (0.1.16) and by the boundary test — if PdfPig's API churns, the break is contained to
one internal file.

**Consequence for the dep table:** the `PdfPig` row's status changes from *test-only* to *in
use — core* (task 4 amends CLAUDE.md and `docs/features.md` §5).

## 3. What PdfPig gives us — verified

Retrieved from Context7 (`/uglytoad/pdfpig`, the README and wiki) on 2026-12-12, and matched
against the repo's existing test usage (`SkiaPdfExporterTests` opens exported PDFs with
`PdfDocument.Open`).

| API | What it gives |
|---|---|
| `PdfDocument.Open(path \| stream, ParsingOptions?)` | the document; `NumberOfPages`, `GetPage(n)`, `GetPages()` |
| `Page.Width` / `Page.Height` | page size **in points** (already read by the exporter tests) |
| `Page.CropBox` / `Page.Rotation` | visible region; clockwise degrees (0/90/180/270) |
| `Page.Letters` | `IReadOnlyList<Letter>` — the per-glyph set below |
| `Letter.Value` | the glyph's text |
| `Letter.Location` | `PdfPoint` — where the PDF was instructed to begin drawing the glyph; **origin lower-left, Y up** |
| `Letter.Width` | the advance after the glyph (can exceed the glyph rectangle) |
| `Letter.FontSize` | **unscaled relative text units — not points.** Calibration required (task 1) |
| `Letter.FontName` | the font used, if available |
| `Letter.GlyphRectangle` | smallest rectangle containing the glyph's visible region — in points |
| `Letter.StartBaseLine` / `EndBaseLine` | baseline ends — detect rotation; `TextDirection` says which |
| `Page.Text` | raw page text (content order, not reading order) |
| `Page.GetWords(NearestNeighbourWordExtractor.Instance)` | words, geometry-aware |
| `Page.GetImages()` | `IPdfImage` set — `Bounds` (placement rectangle, points), `WidthInSamples`/`HeightInSamples`, `TryGetPng(out bytes)`, `TryGetBytes`, `RawBytes` |

Two facts that shape the design:

- **PDF coordinates are lower-left origin, Y up.** The model is top-left origin, Y down. Every
  Y read is `page.Height - y`. X is already left→right in points.
- **`Letter.FontSize` is not points.** It is "internal to the PDF" per the docs. The repo's
  exporter writes known sizes (`w:sz` half-points → Skia → PDF), so task 1 measures the
  relationship empirically instead of assuming one. Fallbacks if the scale is not a clean
  constant: derive the effective size from `GlyphRectangle.Height`, or read the text matrix.
  The probe decides; the plan records the answer, not a guess.

## 4. The reconstruction

Slice 1 reconstructs **text and images**. The algorithm, in the order it runs:

1. **Per page:** open with `PdfDocument.Open`; read `Width`/`Height` (points).
2. **Lines:** take `page.Letters`; group by baseline Y within a tolerance (a fraction of the
   median glyph height — the tolerance is calibrated in task 1, not guessed); order each line
   by X. A rotated letter (`TextDirection` not the common rotation) is recorded and skipped —
   slice 1 does not reconstruct rotated text.
3. **Paragraphs:** a new paragraph starts where the vertical gap between consecutive lines
   exceeds a threshold, or where the effective font size changes materially. Both thresholds
   are calibrated against the exporter's own output (task 1) — Word's paragraph gap is
   `SpacingAfter` + line pitch, and the probe measures what the exporter actually writes.
4. **Runs:** within a paragraph, split where `FontName` or effective `FontSize` changes;
   each run carries text + size + name. Bold/italic inference from font *names* ("Bold"
   suffixes) is **not** slice 1 — recorded as a later slice, because it is a heuristic that
   would silently mis-format.
5. **Images:** `page.GetImages()` per page; `TryGetPng` for PDF-bitmap images, `RawBytes` for
   directly-embedded JPEGs (`TryGetBytes` returns false for JPEG — verified fact from the
   wiki); placement from `Bounds` (points → the model's width/height); images join the flow
   at their Y position among the paragraphs.
6. **Page geometry:** the first page's `Width`/`Height` state the document's page size
   (portrait/landscape follows). Margins are **not** recoverable from geometry alone — a
   reconstructed document keeps the model's default margins, recorded as a limitation.

What the reconstruction cannot state is documented on `LoadPdf`, the same rule
`ToHtml`/`ToMarkdown` follow: stated, not silently dropped.

## 5. Public surface

```csharp
WordDocument doc = WordDocument.LoadPdf("report.pdf");
WordDocument doc = WordDocument.LoadPdf(stream);
```

- `LoadPdf` — the `Load` category: it returns the model, like every other entry point. The
  alternative name considered was `FromPdf`; `LoadPdf` was chosen for discoverability next to
  `Load`, with the reconstruction nature documented on the method.
- Sync only in slice 1. An async variant is a later slice if a consumer asks (the sync path
  reads the file bytes first, as `LoadAsync` does).
- The converter (`Operations/PdfToDocxConverter`) is **internal** — the
  `HtmlConverter`/`MarkdownConverter` precedent: converters are internal, the surface lives on
  `WordDocument`.

## 6. What this slice does not do

Recorded, not papered over:

- **Tables** — reconstruction needs rule-line detection (long thin `GlyphRectangle`s / drawing
  operators) and column inference. A later slice; a reconstructed PDF table arrives as text.
- **Headings** — a font-size → heading-level heuristic is a later slice; slice 1 keeps the
  size as run formatting, which is the honest statement of what was measured.
- **Lists** — bullet/number glyph detection is a later slice.
- **Hyperlinks** — link annotations (`Page.GetLinks`) are a later slice.
- **Bold / italic / underline** — font-name inference is a later slice (see §4.4).
- **Rotated text** — recorded and skipped (§4.2).
- **Multi-column layouts, footnotes, comments** — not reconstructed; a PDF carries no markup
  for them beyond geometry.
- **Margins** — not recoverable (§4.6).

## 7. Validation plan

- **Task 1 is a throwaway probe** (the §18/§23 convention: probes are deleted after the run).
  It measures `Letter.FontSize`, baseline Y, and paragraph gaps against the exporter's own
  output for known sizes, and records the answer in this plan before any converter code lands.
- **Unit tests** exercise every public method's direct path (the quality gate): `LoadPdf` on a
  PDF exported from a document with known text, sizes and fonts — assert paragraph count, text,
  run font size and name; page size; the rotation skip; the image paths (PNG via `TryGetPng`,
  JPEG via `RawBytes`).
- **Round-trip test:** docx → `SavePdf` → `LoadPdf` → `SaveAs` docx → `Load` → text matches.
- **Boundary:** `PublicBoundaryTests` keeps passing — no PdfPig type in any public signature.
- **Coverage:** `dotnet test --collect:"XPlat Code Coverage"` — line ≥ 95% (the gate).
- **Suite:** all 1111 + 57 tests stay green.

## 8. Task breakdown

### Task 1 — Calibrate the metrics (probe)

Measure, against the exporter's own output: the `Letter.FontSize` → points relationship; the
baseline-Y tolerance that groups one line; the paragraph-gap threshold; the line-pitch
signature of `SpacingAfter`. Record the answers in §9. **No shipped code.** Probe deleted.

### Task 2 — The converter and the surface

`Operations/PdfToDocxConverter` (internal) + `WordDocument.LoadPdf(path)` / `LoadPdf(stream)`.
Lines → paragraphs → runs per §4 with the calibrated constants. Page size from the first page.
Tests per §7. **Acceptance:** round-trip test green; boundary green; coverage ≥ 95%.

### Task 3 — Images

`page.GetImages()` → `WordImage` in flow order; PNG via `TryGetPng`, JPEG via `RawBytes`;
size from `Bounds` in points. Tests: a document with an image survives the PDF round trip with
its bytes; a JPEG-only PDF recovers. **Acceptance:** image tests green; boundary green.

### Task 4 — Dep table and docs

Amend CLAUDE.md's `PdfPig` row (test-only → in use, core) and the placement note (§2 resolves
it); `docs/features.md` §5 table and §6 item 6; README (Load section, Status, roadmap — G.1
complete). **Acceptance:** docs match the code; `dotnet list package` shows the shipped set.

### Later slices — recorded, not scheduled

Tables (rule detection), headings (size heuristic), lists (glyph detection), hyperlinks
(`GetLinks`), bold/italic inference, rotated text, async `LoadPdf`, per-page sections.

## 9. Calibration results (task 1 — to be filled by the probe)

_(pending — the probe records what it measured here before task 2 lands)_

---

## Quality gate (unchanged)

Coverage ≥ 95% before any commit that modifies code; every public method has a direct-path
unit test; `dotnet test` green after every task. The allowed-deps table is amended by task 4
(`PdfPig` status only — no new package).