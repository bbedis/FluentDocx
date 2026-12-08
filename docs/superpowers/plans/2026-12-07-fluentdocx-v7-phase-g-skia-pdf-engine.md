# FluentDocx v7 Phase G — the Skia PDF layout engine

**Date:** 2026-12-07
**Branch:** `bionic/v7-phase-g-pdf-rendering`
**Supersedes the v7 plan's §G.3 decision** ("PDF export fidelity — explicitly not pursued"): the
product owner directed that a layout-accurate `.docx` → `.pdf` path be built on SkiaSharp. This
document is the plan for that slice; the v7 plan's §G.2 (DOCX → image rasterization) falls out of
it for free, because the same layout engine draws to any `SKCanvas`.

---

## 1. The objective, stated precisely

Export a `WordDocument` to PDF that looks like what Word would show for the same `.docx`:
the same page geometry, the same line breaks, the same table geometry, the same fonts.
Aspose.Words calls this "rendering" — converting a flow-layout document into a paginated,
fixed-layout one with a layout engine that mimics Microsoft Word's. That is exactly the
archetype being followed here: **a pagination engine over the run-based model, drawing
through Skia.**

What "as accurately as possible" means, bounded honestly:

| Fidelity factor | Word/Aspose | This engine, v1 |
|---|---|---|
| Page geometry (size, margins, orientation) | from `w:pgSz`/`w:pgMar` | loader now reads them into the model; renderer honours them, defaults A4/1in when unset |
| Line breaking | Word's shaper + font metrics | Skia's own text measurement (`SKFont.MeasureText`/`BreakText`) — same glyphs, so the same breaks for the same font; a document whose font is substituted breaks differently (unavoidable, Aspose included) |
| Line spacing rules | `w:line` + `w:lineRule` | the model's `WordLineSpacingRule` (Single/Multiple/Exactly/AtLeast) maps directly |
| Fonts | embed subsets, substitute missing | `SKTypeface.FromFamilyName` resolves system families; Skia's PDF backend embeds the subsets it draws; substitution recorded, not silent |
| Tables | Word's table algorithm | fixed grid from `ColumnWidths` when stated, equal split otherwise; rows are the atomic page-break unit |
| Headers/footers | per section, per page | document-global (the model's limit), drawn on every page; PAGE/NUMPAGES fields resolve to real numbers |
| Hyperlinks | link annotations | styled text only — SkiaSharp exposes no PDF annotation API (verified) |
| Footnotes | page-bottom area | inline (the model carries them as elements; a page-bottom area is a later slice) |

## 2. Architecture

The engine is a **pagination pass over the model**, then a **drawing pass per page**. Both live
in a new internal folder `FluentDocx/Rendering/`; the only public type is
`SkiaPdfExporter : IPdfExporter` beside `QuestPdfExporter`, selected per document through
`EngineOptions.Pdf` — the existing strategy seam, no new abstraction.

```
FluentDocx/
├── Model/            (+ page geometry: PageWidthPt/PageHeightPt/Margin*Pt, read by the loader)
├── Serialization/
│   ├── SkiaPdfExporter.cs        public IPdfExporter — composes, then writes via SKDocument.CreatePdf
│   └── OpenXmlDocxLoader.cs      (+ reads w:pgSz / w:pgMar)
└── Rendering/        internal — the layout engine, Skia types never cross the public surface
    ├── SkiaFontResolver.cs       (family, bold, italic) → SKTypeface, cached; strict-match fallback
    ├── TextLineLayout.cs         wraps a run sequence into positioned segments: wrap, tabs,
    │                             tracking, super/subscript baseline, line height per rule
    ├── BlockLayout.cs            paragraph → blocks: spacing, indents, keep rules, page breaks
    ├── TableLayout.cs            grid, rows as break units, cell geometry, merges, repeat header
    ├── PageComposer.cs           flows blocks into pages; headers/footers; watermark; fields
    └── SkiaCanvasRenderer.cs     draws laid-out pages onto an SKCanvas (PDF and PNG share it)
```

Dependency direction: `Rendering/` reads `Model/`'s **public surface** only (the same discipline
`Template/` follows). Skia types stop at `Rendering/` + `SkiaPdfExporter`; the public API keeps
its "never leaks QuestPDF/SkiaSharp/OpenXml" rule.

### 2.1 Units

The model speaks **points** everywhere (`FontSize`, `SpacingBefore`, tab-stop positions, column
widths). PDF pages are points (1 pt = 1/72 in). The loader converts twips → points once, at the
boundary (`ReadMarginPoints` already does this for cell margins). No other unit conversion exists
in the engine — one convention, like the rest of the codebase.

### 2.2 Pagination rules (Word's, simplified)

- Content box = page − margins. A block flows down it; when the next line would cross the
  bottom, the page ends.
- A **row is atomic**: it moves whole to the next page unless it is taller than a full page,
  then it splits by lines. `RepeatHeader` rows re-print on every continuation page.
- `PageBreakBefore`, `WordSection` → hard break. `KeepWithNext`/`KeepLines` → the kept group
  moves together when it fits; when it cannot fit on an empty page it lays out anyway (Word's
  behaviour, not an exception). `WidowControl`/orphans: v1 keeps the Word default of at least
  one line over and one line down — enforced through `KeepLines` semantics on the paragraph.
- Tables split at row granularity; a table taller than a page splits internally.
- Vertical merge (`RowSpan`): the anchor cell's content is laid out once, spanning the merged
  rows' combined height; continuation cells draw no content and no duplicate borders.

### 2.3 Text layout

Each paragraph's run sequence is wrapped left-to-right:

- **Wrapping** breaks at spaces using `SKFont.BreakText`-style measurement per run font; a run
  that spans a break is split between two lines.
- **Tabs**: the paragraph's `TabStops` when stated; otherwise Word's default grid (36 pt).
  Left/center/right/decimal alignments against the stop; leaders (dots) drawn as measured dot
  runs. A literal `'\t'` in run text (the D3.2 path) lands here too.
- **Character spacing** (tracking): added per advance; Skia's `SKFont.LetterSpacing` when the
  4.x binding exposes it, else manual per-glyph advance (measured, so wrapping stays correct).
- **Super/subscript**: size scaled (Word renders them at ~65% of the run size — the renderer uses
  a stated constant, recorded) and baseline shifted by the font metrics.
- **Line height**: from the tallest font on the line (ascent+descent), then the paragraph's
  `LineSpacingRule`: Single/Multiple scale it, Exactly pins it, AtLeast floors it.
- **Underline/strike**: drawn at the font-metric positions Skia reports, per run style
  (`WordUnderline` styles map to weight/pen choices; DoubleStrike draws two lines).
- **Highlight**: a rect behind the run's segments, drawn before the glyphs.

### 2.4 Fonts

`SkiaFontResolver` caches `(family, bold, italic) → SKTypeface`:

1. `SKFontManager.Default.MatchFamily(family, style)` — strict; null means not found.
2. Not found → fall back through a documented chain (the family's own substitution is already
   applied by Skia inside `FromFamilyName`; the resolver records that a substitution happened so
   the renderer could one day surface it — v1 keeps it quiet, like Aspose's font-substitution
   tables do internally).
3. Size is applied per draw (`SKFont.Size`), not baked into the typeface.

The PDF backend embeds the subsets it draws — the Aspose "EmbedFontsMode.Subset" behaviour,
for free. Bundling a font (§G.4 of the v7 plan) remains deferred and orthogonal: when a font is
bundled it is registered with the font manager and everything above is unchanged.

### 2.5 What reuses what

- `IPdfExporter` / `EngineOptions.Pdf` — the seam. `SkiaPdfExporter` is a drop-in strategy.
- The model's resolution rules — run refines paragraph, paragraph refines style, style refines
  default: the same `RunPropertyMapper`-style resolution the QuestPDF path uses is re-expressed
  in the renderer (one place: `ResolvedRun`), not copied per caller.
- `CanonicalPackage` determinism does **not** apply — PDF output carries creation metadata and
  embedded-font order; the determinism contract was always a `.docx` contract (v7 §E.0).

## 3. Page geometry plumbing

- `DocumentModel` gains `PageWidthPt`, `PageHeightPt`, `MarginTopPt`, `MarginBottomPt`,
  `MarginLeftPt`, `MarginRightPt` (all `double?`).
- `OpenXmlDocxLoader` reads `w:pgSz` (w/h, orient) and `w:pgMar` (twips → points) when present.
- `OpenXmlDocxSerializer` writes `w:pgSz`/`w:pgMar` when the model states them (currently it
  writes only `w:orient`) — so a loaded document round-trips its geometry through `.docx` too.
- `SkiaPdfExporter` honours the model's geometry; where unset it uses A4 portrait/landscape
  (matching `QuestPdfExporter`'s default) with 1 in margins (Word's default).
- Orientation stays the model's business (`WordPageOrientation`); explicit width/height win when
  both are stated, as in Word.

## 4. Limitations recorded, not papered over

1. **Hyperlink annotations** — none in v1 (no Skia PDF annotation API). Links render as
   coloured, underlined text. The `.docx` keeps real links; only the PDF flattens them.
2. **Footnotes/endnotes** render inline (as the QuestPDF path does). A page-bottom footnote
   area is a pagination change of its own — a later slice.
3. **Font substitution changes line breaks.** A document asking for Calibri on a machine without
   it breaks lines at the fallback's metrics. Word does the same; Aspose ships substitution
   tables — out of scope for v1.
4. **TOC fields** render their placeholder (Word fills them on open; there is no field-update
   engine here). Same decision as the QuestPDF path.
5. **Complex scripts / RTL** — the model carries the flags; the renderer draws LTR flow. Skia
   shapes RTL text correctly when asked, but bidi reordering of a paragraph is a slice of its own.
6. **Justified alignment** — v1 renders Left/Center/Right; `Justify` needs inter-word spacing
   distribution, deferred (recorded, tested-as-Left for now).

## 5. Validation plan

Per the repo's quality gate (coverage ≥ 95%, `.docx` verified by XML inspection, `.pdf` by
smoke test — here the smoke test grows teeth):

1. **Unit** — every layout rule above: wrap width, break positions, tab stops, line-height per
   rule, pagination counts, table geometry, merges, repeat header, keep rules, page breaks.
2. **Round-trip** — build a document → `SaveAs(.docx)` → `Load` → export PDF: the PDF's text
   equals the source's (extracted with PdfPig, an allowed dep, test-only use), page count is
   sane, geometry survives the `.docx` hop.
3. **Visual** — the same layout engine draws to an `SKSurface`; tests write PNG previews of
   every page of a feature-rich document to `samples-output/pdf-preview/` for eyeball
   comparison against the `.docx` opened in Word. This is the "looks like Word" check; it is
   human-reviewed, and the PNGs are the artefact.
4. **Real documents** — the `samples-output/*.docx` files the samples generate are loaded and
   exported; none may throw, all must produce readable text.

## 6. What this slice does not do

- PDF → DOCX (§G.1, PdfPig) — separate slice.
- DOCX → image as a public feature (§G.2) — the renderer can already do it; the public surface
  for it is a later decision.
- Font bundling (§G.4) — still deferred, unchanged.
- Page setup as a *public authoring* API on `WordDocument` — v1 reads geometry from loaded
  documents and defaults for created ones; an authoring API (`doc.PageSetup(...)`) is the
  obvious follow-on and needs its own plan (public surface ⇒ public tests ⇒ coverage).
---

## 7. Task breakdown

Added during execution: the plan as written had no task list, so it could not be executed task by
task. These tasks are cut along §2's file boundaries — the seams the decomposition already names.

### Task 1: The measurement seam and the line wrapper

`Rendering/FontSpec.cs`, `Rendering/ITextMeasurer.cs`, `Rendering/SkiaTextMeasurer.cs`,
`Rendering/SkiaFontResolver.cs`, `Rendering/TextLineLayout.cs`. Internal only; no public change;
QuestPDF untouched.

The layout engine must not name a Skia type. It measures text through `ITextMeasurer`, an interface
whose only job is *advance width in points for a font spec* — dependency inversion, so the pagination
engine is testable with a deterministic measurer and Skia is one implementation of it. `SkiaTextMeasurer`
is that implementation over `SKFont.MeasureText`.

Behaviour, each behind a test that fails first:
- wrapping a run sequence into lines at a given width, a run split across a break;
- character spacing (tracking) widening the measured advance;
- super/subscript scaling the size (~65%, a stated constant) and shifting the baseline;
- line height from the tallest font on the line, then the paragraph's `WordLineSpacingRule`
  (Single/Multiple scale, Exactly pins, AtLeast floors);
- tab stops: stated stops, else Word's 36 pt default grid, with left/center/right alignment.

### Task 2: Paragraph to page

`Rendering/PageGeometry.cs`, `Rendering/BlockLayout.cs`, `Rendering/PageComposer.cs`,
`Rendering/SkiaCanvasRenderer.cs`, `Serialization/SkiaPdfExporter.cs`.

The first real PDF output: page geometry from the model (adopting the uncommitted §3 plumbing),
paragraphs, headings, rules, section breaks, document-global header/footer with PAGE/NUMPAGES
resolved, page breaks and keep rules. `EngineOptions.Pdf` still defaults to QuestPDF in this task —
the swap is Task 5, once the Skia path covers what QuestPDF did.

### Task 3: Tables

`Rendering/TableLayout.cs` plus the table drawing in `SkiaCanvasRenderer`.

Column grid (stated widths, else equal split), rows as the atomic page-break unit, a row taller than
a page splitting by lines, `RepeatHeader` re-printing, col-span, vertical merge, per-side borders,
cell shading, cell margins, nested cell content.

### Task 4: The rest of the element set

Images, hyperlinks, bulleted/numbered lists, the watermark, fields, footnotes/endnotes/comments
inline — whatever `QuestPdfExporter` renders today, the Skia renderer must render too, or the removal
in Task 5 loses it.

### Task 5: Remove QuestPDF

Flip `EngineOptions.Pdf` to `SkiaPdfExporter`, delete `QuestPdfExporter.cs` and
`QuestPdfRenderTarget.cs`, drop the `PackageReference`, port `QuestPdfExporterTests.cs` and every
test that asserts QuestPDF behaviour onto the Skia path, and amend CLAUDE.md's allowed-deps table,
README and docs/features.md.

### Task 6: Validation

Round-trip (build → `.docx` → `Load` → PDF, text equal), the real `samples-output/*.docx` files
loaded and exported, PNG previews of a feature-rich document for eyeball comparison, coverage ≥ 95%.
