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
use — core* (CLAUDE.md amended with task 2; `docs/features.md` §5 amended with task 4).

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
   slice 1 does not reconstruct rotated text. *(Amended 2026-12-13, the rotated-text slice —
   task 10: `Rotate90`/`Rotate270` letters recover as text, banded on their constant X;
   `Rotate180` and diagonal `Other` stay skipped, recorded in §6.)*
3. **Paragraphs:** a new paragraph starts where the effective font size changes (§9.4 — the
   only boundary the probe could evidence; a gap threshold cannot be calibrated from a
   default document because same-size paragraphs and wrapped lines are geometrically
   identical). The consequence — consecutive same-size paragraphs merge into one — is
   recorded as a limitation on `LoadPdf`, and the fix (a per-face line-pitch table) is the
   §23 metrics effort, a later slice.
4. **Runs:** within a paragraph, split where the subset-stripped `FontName` or the bold/italic
   state changes (§9.5); each run carries text + `PointSize` + name + the bold/italic flags read
   from `FontDetails` (§9.6 — the probe confirmed the exporter's faces set them). The family name
   is kept as the PDF names it (a style suffix may remain); the flags are the authoritative style.
   Underline is not a font flag — a PDF draws it as a path — and stays a later slice.
5. **Images:** `page.GetImages()` per page; `TryGetPng` for PDF-bitmap images, `RawBytes` for
   directly-embedded JPEGs (`TryGetBytes` returns false for JPEG — verified fact from the
   wiki); placement from `Bounds` (points → the model's width/height); images join the flow
   at their Y position among the paragraphs.
6. **Page geometry:** *(amended 2026-12-13, the per-page sections slice — task 9)* geometry
   is carried **per page**: a page whose `Width`/`Height` differ from the group before it
   (within half a point) ends that group with a `WordSection` break carrying the ended
   geometry, and the document-global statement is the last page's. The first draft of this
   item took the first page's size for the whole document. Margins are **not** recoverable
   from geometry alone — a reconstructed document keeps the model's default margins,
   recorded as a limitation.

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
- The engine is reached through a **public seam**: `IPdfImporter` (public contract, model types
  only) with the internal `PdfPigImporter` (PdfPig) behind it, wired as the
  `EngineOptions.PdfImporter` strategy and reached by `WordDocument.LoadPdf`. *Refined during
  implementation (2026-12-12, after the initial internal-converter plan):* the product owner
  asked for the engine to be substitutable — another library, or one this project ships later —
  so the bare internal static became an `IPdfImporter` implementation behind a public seam. The
  boundary is unchanged (no PdfPig type in a public signature); `LoadPdf` gained the `Load`-style
  `EngineOptions` overloads, and the other four engines are public classes while this one is
  internal — a deliberate difference, so the swappable engine is not part of the nameable surface.

## 6. What this slice does not do

Recorded, not papered over:

- **Tables** — ✅ built 2026-12-13 (task 11): rule detection. `Page.Paths` (public in 0.1.16 —
  probe-measured) exposes every painted path; a rule is a thin long rectangle (≤ 2.5 pt in its
  thin dimension, ≥ 5 pt in its long one), clips excluded. Rules group into tables by bounding-box
  proximity (1 pt epsilon — two tables on a page are a line of text apart, so the closure never
  bridges them), their positions cluster into boundary levels (1 pt tolerance), and a group is a
  table only at two row and two column boundaries or more — a fully-bordered paragraph's four
  lines (two of each) stay a paragraph. Letters inside the grid are consumed by the table (the
  flow never emits them twice); each cell keeps its runs' size/family/bold/italic/link reading.
  The table states single borders on every side and column widths from the boundary levels.
  Recorded remainders: a **borderless table** carries no rules and stays text (column inference
  was the alternative and was not built — a heuristic on aligned text misfires on two-column
  layouts and CVs); a **one-row table** (two row boundaries) stays text; a **table spanning
  pages** is two tables (the reconstruction is per page); an **underline inside a cell** is a
  rule and may split the row; **images inside cells** stay in the flow; **rotated text inside a
  cell** stays in the flow.
- **Headings** — ✅ built 2026-12-13 (task 7): a font-size → heading-level heuristic. The
  body size is the document's most frequent effective size (a tie takes the smaller, so
  fewer paragraphs are promoted); sizes above it rank downward into levels 1–9. The size
  stays as run formatting and the level is stamped on top. It is a heuristic — a PDF
  carries no style information, the size is the only evidence, and a one-off larger line
  (an emphasised sentence) is promoted with the real headings; recorded, not papered over.
- **Lists** — ✅ built 2026-12-13 (task 6): bullet/number glyph detection — a line whose
  leading glyphs are a bullet ("•▪·●○") or a numbered marker (`^\d{1,3}[.)]` with no digit
  after it, so "3.14" stays a paragraph) becomes a `WordListItem`, marker stripped, never
  merged with its neighbours. Markers outside the set (private-use Dingbats codes) and the
  item's indent/hanging geometry are not recovered — recorded, not papered over.
- **Hyperlinks** — ✅ built 2026-12-13 (task 5): link annotations recover onto their runs.
  The API is `Page.GetHyperlinks()` — the `GetLinks` name this plan first recorded does not
  exist in 0.1.16 (Context7 + a throwaway probe of the pinned package corrected it).
- **Underline** — a PDF draws it as a path operation, not a font flag; a later slice. (Bold and italic *are* read — `FontDetails`, §4.4/§9.6.)
- **Rotated text** — ✅ built 2026-12-13 (task 10), with a recorded remainder: `Rotate90`
  and `Rotate270` letters recover as text (banded on their constant X, reading order along
  Y — PdfPig's labels face the text, not the matrix angle, probe-measured); the rotation
  itself is not representable in the model and is not written. `Rotate180` (upside-down)
  and `Other` (diagonal — usually chrome, a watermark; recovering it into the flow would
  contaminate the document) stay skipped, recorded.
- **Multi-column layouts, footnotes, comments** — not reconstructed; a PDF carries no markup
  for them beyond geometry.
- **Margins** — not recoverable (§4.6).
- **Same-size paragraph boundaries** — consecutive paragraphs at one size merge into a single
  paragraph (§9.4); the fix is a per-face line-pitch table, the §23 effort.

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

### Task 1 — Calibrate the metrics (probe) — ✅ done 2026-12-12 (§9)

Measure, against the exporter's own output: the `Letter.FontSize` → points relationship; the
baseline-Y tolerance that groups one line; the paragraph-gap threshold; the line-pitch
signature of `SpacingAfter`. Record the answers in §9. **No shipped code.** Probe deleted.

### Task 2 — The converter and the surface — ✅ done 2026-12-12 (slice 1)

`Operations/PdfToDocxConverter` (internal — later refined to the `IPdfImporter` seam + internal `PdfPigImporter`, §5) + `WordDocument.LoadPdf(path)` / `LoadPdf(stream)`.
Lines → paragraphs → runs per §4 with the calibrated constants. Page size from the first page.
Tests per §7. **Acceptance:** round-trip test green; boundary green; coverage ≥ 95%.

*Reordering recorded at build time (2026-12-12):* the `PdfPig` PackageReference and the
CLAUDE.md dep-table amendment that task 4 planned landed **with task 2** — the allowed-deps
rule forbids adding a package to a shipped assembly without amending the table in the same
change, so the two could not be split. Task 4 is therefore the README/features.md docs only.

### Task 3 — Images — ✅ done 2026-12-12 (commit b08f2b1)

`page.GetImages()` → `WordImage` in flow order; PNG via `TryGetPng`, JPEG via `RawBytes`;
size from `Bounds` in points. Tests: a document with an image survives the PDF round trip with
its bytes; a JPEG-only PDF recovers. **Acceptance:** image tests green; boundary green. —
**Met:** 3 tests green (PNG recovery with placement, JPEG recovery, image interleaved between
two size-changed paragraphs); suite 1123 + 57 green; coverage 96.52% line, converter file
96.15%. Two 0.1.16 API surprises against the wiki, both compiler-caught: `TryGetPng`'s out
and `RawBytes` are `Span<byte>`, not `byte[]` (the wiki FAQ snippet is stale), and `Bounds`
is obsolete — `BoundingBox` replaces it (same members). The direct-JPEG `RawBytes` branch is
exercised only when a foreign PDF embeds a JPEG directly; the exporter re-encodes, so the
JPEG-source test asserts format ∈ {png, jpeg} rather than pinning one.

### Task 4 — Docs (README, features.md) — ✅ done 2026-12-12

CLAUDE.md's `PdfPig` row, placement note and guard line were amended **with task 2** (see the
reordering note above). What remained, now done: `docs/features.md` — Load row (`LoadPdf`),
test state (1180 = 1123 + 57, coverage 96.52% measured on this branch), the `FluentDocx.Conversion`
note (resolved: no assembly created, conversion lives in core), §5 PdfPig row (test-only →
in use) and the amendment line, §6 item 6 (conversion: PDF → DOCX built, slice 1, limits
stated); README — Load-a-PDF section with the reconstruction limits, Dependencies (four →
five, PdfPig in core), Status, roadmap (G.1 slice 1 complete, G.2 pending). **Acceptance:**
docs match the code; `dotnet list package` shows the shipped set. — **Met.**

### Task 5 — Hyperlinks — ✅ done 2026-12-13

`Page.GetHyperlinks()` (0.1.16 — see the §6 correction above) → a reference-keyed letter→URI
map (`Hyperlink.Letters` are the page's own `Letter` instances — probe-measured 2026-12-13),
threaded through the line grouping; `RunsOfLine` splits runs at link boundaries and stamps
`WordRun.HyperlinkUrl`, which the serializer already writes as a `w:hyperlink` around the run.
First-wins for overlapping links; a link stating no URI (an internal destination) is skipped.
The Skia exporter writes no annotations, so the tests use a handcrafted PDF
(`BuildPdfWithLink`): full-line recovery, boundary split, and the docx round trip. One
behaviour recorded, not changed: an all-linked paragraph reads back as `WordHyperlink` (the
loader's existing shape — text + URL, the paragraph's formatting not carried); the fidelity
work is deferred (2026-12-13 decision), so the test asserts the shape it has.
**Acceptance:** suite 1148 + 57 green, coverage 96.29% (importer file 96.31%), boundary green.
— **Met.**

### Task 6 — Lists — ✅ done 2026-12-13

Glyph detection in the line grouping: a line whose leading glyphs are a bullet
(`•▪·●○`, the exporter's own markers plus the common bullets) or a numbered marker
(`^\d{1,3}[.)](?!\d)` — the no-digit-after lookahead keeps "3.14 is pi" a paragraph)
closes any open paragraph and becomes a `WordListItem` with the marker stripped across
the line's runs (the marker may be a run of its own or the head of the text run). An item
never merges with its neighbours — the marker is the only list evidence a PDF carries.
The exporter draws lists as glyphs, so unlike hyperlinks the tests use the exporter's own
PDFs: bullets, numbers, flow order against paragraphs, and the decimal false-positive
guard. The item's indent/hanging geometry and out-of-set markers (private-use Dingbats)
are not recovered — recorded in §6. **Acceptance:** suite 1152 + 57 green, coverage 96.34%
(importer file 96.53%), boundary green. — **Met.**

### Task 7 — Headings — ✅ done 2026-12-13

The size heuristic above, in `MarkHeadings`: a whole-document pass after the pages
reconstruct (the body size is a document-wide fact, not a page one), stamping
`WordParagraph.HeadingLevel` — the serializer derives the `w:pStyle` from it, so no
style registration is needed. List items are never headings. Tests: a document whose
sizes alternate (18/12/14/12 — neighbouring same-size paragraphs would merge under
§9.4, so the test alternates) promotes 18→1 and 14→2 and leaves the 12s plain; a
one-size document promotes nothing. **Acceptance:** suite 1154 + 57 green, coverage
96.35%, boundary green. — **Met.**

### Task 8 — Async `LoadPdf` — ✅ done 2026-12-13

`WordDocument.LoadPdfAsync(path, ct, options)` mirrors `LoadAsync`: reads the file
bytes asynchronously, then delegates to the synchronous `LoadPdf(Stream, EngineOptions)`
— the reader itself has no async API (PdfPig parses synchronously), so the async
surface is the file read, stated in the XML doc. Tests: a path round trip and the
null-path throw. **Acceptance:** suite 1156 + 57 green, coverage 96.36%, boundary
green. — **Met.**

### Task 9 — Per-page sections — ✅ done 2026-12-13

Geometry per page (§4 item 6, amended): a page whose size differs from the group before
it — within half a point, the baseline tolerance's precedent — ends that group with a
`WordSection` break carrying the ended geometry; the document-global statement is the
last page's. A uniform document adds no break (the existing count assertions guard it).
The test reuses the exporter's mixed-orientation setup (portrait section + landscape
document-global): the reconstruction returns paragraph / break(612×792) / paragraph and
the landscape document-global. **Acceptance:** suite 1157 + 57 green, coverage 96.36%,
boundary green. — **Met.**

### Task 10 — Rotated text — ✅ done 2026-12-13

`GroupIntoLines` bands three orientation-sorted streams instead of one: horizontal on
baseline Y (unchanged), `Rotate90` and `Rotate270` on their constant X — reading order
along Y (top-to-bottom for 90, bottom-to-top for 270; the probe of 2026-12-13 measured
the labels face the text, not the angle: `0 -1 1 0` is `Rotate90`). Lines then sort into
flow order by their highest letter's Y, so a rotated line interleaves with horizontal
text and images at its place. `Rotate180` and diagonal `Other` stay skipped (§6). The
test handcrafts one line per orientation at three sizes (the exporter never writes
rotated text): the three recover in flow order with their sizes, the diagonal is absent.
**Acceptance:** suite 1158 + 57 green, coverage 96.37%, boundary green. — **Met.**

### Task 11 — Tables — ✅ done 2026-12-13

Rule detection through `Page.Paths` (the plan's first assumption — that the drawing
operators were unreachable — was wrong: `Paths` and `Operations` are public in 0.1.16,
probe-measured 2026-12-13). The probe exported a bordered 3×3 table and read the page
back: twenty stroked rules — eight horizontal at four Y levels, twelve vertical at four
X levels, shared edges drawn twice — plus one page-sized filled background the thinness
check excludes. The importer groups rules by bounding-box proximity, clusters their
positions into boundary levels, requires a two-row-two-column grid or better (a
bordered paragraph's four lines stay a paragraph), assigns the letters inside the grid
to cells — banded on the baseline Y, split into runs exactly as the flow splits a line —
and emits the table at its top rule's Y in the flow. The table states single borders
and the column widths from the levels. The tests: a 3×3 bordered table recovers with
its nine cells, the paragraph beside it survives and the grid's letters never reappear
in the flow; a fully-bordered paragraph stays a paragraph; a one-row table stays text;
a bold cell reads back bold and its neighbour does not. Column inference — the
alternative that would also catch borderless tables — was measured (the probe saw exact
column-start alignment across rows) and not built: it misfires on two-column layouts and
CV-style documents, and the ruled table is the evidence-backed case. **Acceptance:**
suite 1162 + 57 green, coverage 96.41%, boundary green. — **Met.**

### Later slices — recorded, not scheduled

None — every §G.1 slice has landed. (Bold/italic — landed, §4.4/§9.6. Hyperlinks —
landed 2026-12-13, task 5. Lists — landed 2026-12-13, task 6. Headings — landed
2026-12-13, task 7. Async — landed 2026-12-13, task 8. Per-page sections — landed
2026-12-13, task 9. Rotated text — landed 2026-12-13, task 10. Tables — landed
2026-12-13, task 11.)

## 9. Calibration results (task 1 — measured 2026-12-12, probe deleted after the run)

The probe drew a document at known sizes (10/10/14/18 pt paragraphs plus a 12 pt paragraph
wrapping to three lines) through `SkiaPdfExporter`, read it back with PdfPig 0.1.16, and
measured. What it found, in the order task 2 needs it:

1. **`Letter.PointSize` is the size in points, 1:1** — 10, 12, 14, 18 pt came back exactly.
   (`Letter.FontSize` is the PDF-relative value the wiki warns about; it happened to match
   here, but `PointSize` is the documented points member — task 2 uses it.) No scaling
   strategy is needed; the fallbacks §3 recorded (glyph height, text matrix) are not needed.
2. **Lines share an exact baseline Y.** Every letter of one line reported the same
   `Location.Y` (762.50, 750.29, 735.09, 715.00, 697.52, 682.88, 668.23). Line grouping is
   equality-within-a-fraction-of-a-point, not a fuzzy band.
3. **The line pitch inside a paragraph is 1.221 × the size** for this face (10 pt → 12.21,
   12 pt → 14.64/14.65 — jitter ≤ 0.02 pt). It is the face's `hhea` line height — a
   **per-font constant**, which is why no gap threshold can be a universal number.
4. **Two consecutive same-size paragraphs are geometrically identical to one wrapped
   paragraph.** The default document carries no `SpacingAfter`, so the gap between the two
   10 pt paragraphs measured exactly the pitch (12.21) — the same number a wrapped line
   produces. **A size change is the only reliable paragraph boundary** the probe could
   evidence; a gap threshold cannot be calibrated from a default document, and calibrating
   one per font is the §23 per-face metrics effort, not this slice. §4.3 is amended
   accordingly: task 2 splits paragraphs at effective-size changes only, and the limitation
   (same-size paragraph boundaries merge) is recorded on `LoadPdf`.
5. **The font name carries a PDF subset prefix** — `AAAAAA+Carlito`. Task 2 strips everything
   up to and including `+` before the name reaches the model.
6. **`FontDetails` reports `IsBold` / `IsItalic` / `Weight`**, and a dedicated bold/italic probe
   (2026-12-12, deleted after the run) confirmed the exporter's faces set them: `Carlito-Bold` →
   IsBold=True (Weight 700), `Arial-ItalicMT` → IsItalic=True, `Carlito-BoldItalic` → both. Bold
   and italic are therefore **read**, not merely inferable — the reconstruction reads the flags
   from `FontDetails`, not the family name. Underline is *not* a font flag (a drawing operation)
   and stays a later slice.
7. **Spaces have an empty `BoundingBox`** (0×0) — advances come from `Location.X` + `Width`,
   never from the bounding box.
8. **`TextOrientation`** (not the wiki's `TextDirection`) reports `Horizontal` here; rotated
   text is detectable and skipped (§4.2).
9. The left text edge sat at X = 72.00 pt on a 595 × 842 pt page — margins are *observable*
   in principle, but §4.6 keeps the reconstruction on default margins for this slice.
10. PdfPig returns letters in content order, which matched reading order here — task 2 still
    sorts by (Y descending, X ascending) rather than trusting order (§4.2).

**Aspose.Words cross-check (Context7, 2026-12-12).** Aspose loads PDFs into its DOM through
`LoadFormat.Pdf` / `PdfLoadOptions` — the same shape as this plan (PDF → document model, not
a byte round-trip). Its `RecoveryMode` (default `TryRecover`) is the lenient-parsing concept
PdfPig exposes as `ParsingOptions.UseLenientParsing`; Aspose publishes no reconstruction
fidelity statement either, which is why §1's "fidelity is reported, not promised" stands.
Aspose's reconstruction internals are closed, so nothing above contradicts them.

---

## Quality gate (unchanged)

Coverage ≥ 95% before any commit that modifies code; every public method has a direct-path
unit test; `dotnet test` green after every task. The allowed-deps table's `PdfPig` row
(status only — no new package) was amended **with task 2**, per the reordering note above.