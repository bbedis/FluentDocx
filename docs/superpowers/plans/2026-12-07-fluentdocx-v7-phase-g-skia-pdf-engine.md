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
| Tables | Word's table algorithm | fixed grid from `ColumnWidths` when stated — scaled down column by column when the grid is wider than the content box, the way Word keeps a table inside the text column — equal split otherwise; rows are the atomic page-break unit |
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

---

## 8. Execution notes (added while building)

Tasks 1–4 and 6 are built; task 5 (removing QuestPDF) is **not** — it changes the library's
default and drops a dependency, so it waits on a decision. What differs from the plan as
written, and what was recorded rather than papered over:

**The measurement seam grew a second job.** `ITextMeasurer` was specified as "advance width
only"; line height and the baseline need vertical metrics, so it now also answers
`MeasureAscent`/`MeasureDescent`. `LaidLine` carries the baseline; the line-spacing rules change
the height, never the baseline, and the space a rule adds falls below the text.

**A false statement is not a statement.** The `.docx` writer emits `w:b` only when the answer is
true, so Word never sees a "not bold" and inherits the style's instead. `RunResolver` reads the
chain the same way — a false at the run or the paragraph falls through to the style — or every
styled paragraph built through `AddParagraph` would lose its style.

**Deviations from the QuestPDF path, each in Word's favour:**

- The watermark is centred on the page (Word's diagonal watermark), not parked at 35% of the
  height as the QuestPDF path did.
- Numbered lists count (`1.`, `2.`, `3.`) and restart after a break; the QuestPDF path printed a
  literal `1.` for every item.
- Cell margins default to Word's (`tblCellMar`: 0 top/bottom, 5.4 pt sides), not the QuestPDF
  path's uniform 4 pt padding.
- A round-tripped document carries the `.docx` writer's default geometry (Letter); the renderer's
  A4 fallback applies to a direct export that never went through `.docx`.
- The PDF is cleared to white paper; a transparent PDF renders inconsistently across viewers.

**Recorded limitations (v1), not silent:**

- Rows taller than a full page are placed anyway rather than split by lines — Word places content
  it cannot break; splitting inside a row is a later slice.
- The wave underline family draws as a single line: SkiaSharp 4.x has no wave path effect. The
  dashed family shares one dash pattern rather than nine.
- Tracking is a per-glyph advance (SkiaSharp 4.x exposes no letter-spacing knob on `SKFont` or
  `SKPaint`); kerning between tracked glyphs is the cost.
- A merge continuation draws no content and no borders; the anchor's shading covers only its own
  rectangle, so a merged region is shaded only where the anchor sits.
- The inside-vertical line is suppressed at a merge continuation and never drawn inside a column
  span; the inside-horizontal line is suppressed segment by segment where a continuation sits.
- A header/footer drawn in its margin band is the model's limit (document-global), and the band is
  the margin: a thin margin draws thin chrome.
- An element the QuestPDF path did not render inside a cell (a rule, a note, a comment) is skipped
  in a cell too, so the two engines agree on what a cell carries.

**A bug the groundwork carried:** the committed `TextLineLayout` never advanced `index` on a normal
character — every `LayOut` spun forever, and its tests had never run (the session that committed
them was interrupted first). Fixed by advancing the index; the tests now pass in milliseconds.

**Validation as built:** 1042 tests green; coverage line 97.94% (gate ≥ 95%), the engine's own
classes 90–100%; the 17 `samples-output/*.docx` files all export with readable text; the
round-trip (build → `.docx` → `Load` → PDF) is a committed test; PNG previews of a feature-rich
document land in `samples-output/pdf-preview/` for the eyeball comparison, watermark included
(behind the content, as Word draws it).

**Fidelity follow-ups (after the first eyeball comparison):** the default face and size are now
Word's built-in Normal — Calibri at 11 pt — not the QuestPDF path's 12 pt, so a PDF resolves to
the size Word shows and to Calibri where the machine has it (substituted, recorded, where it does
not). Lists hang: the marker sits at the left and a tab lands the text at a quarter-inch indent,
so wrapped lines align after the marker the way Word wraps a list rather than running the text
back under it.

**Loader fidelity (2026-12-09, after the first eyeball comparison):** the Word-to-PDF gap was in
the *load*, not the renderer. `OpenXmlDocxLoader` flattened each paragraph's runs into one string
— hoisting whichever run stated last to the paragraph — concatenated every paragraph of a cell
into a single string, dropped `w:tcBorders` entirely, and never read the styles part. A loaded CV
therefore lost mixed-run formatting (a bold label bleeding over the plain text after it), the
cell's line structure (a contact block collapsing into one wrapped run), the section rules, and
every named style. Fixed on the load side: one `WordRun` per `w:r` carrying its own `rPr` —
including `w:color`, which had never been read at all — a cell's paragraphs kept as
`WordCell.Elements`, `w:tcBorders` per side (a side stated `nil`/`none` read as an explicit
clear that outranks a table-level line), the referenced named styles registered from the styles
part (only the referenced ones; the package's unused built-ins do not travel), and `w:pStyle`
read back into `StyleName`. The run-formatting hoist to the paragraph now happens for a
single-run paragraph only: across several runs the hoist would bleed one run's statement over the
runs that said otherwise, and Word's per-run truth wins.

**Still structural, recorded not fixed:** Word's single line spacing carries the font's line gap,
which Skia's metrics do not expose (its `Leading` is zero for the faces installed here), so a
single-spaced line stands at ascent+descent rather than Word's taller single; Word's table
autofit sizes columns from content, which this engine does not reproduce (stated widths win,
otherwise an equal split); a header sits in its margin band rather than at a fixed distance from
the page edge; hyperlinks flatten and footnotes render inline. Closing any of these is a slice of
its own, against Word as the reference.

---

## 9. The second eyeball comparison (2026-12-09): the load, the face, and the grid

The loaded CV still did not match Word after the loader-fidelity pass above. The gap was in the
load and in two engine rules, six findings, each with a regression fact:

1. **The body walk is one pass.** The loader swept `Paragraph`s, then `Table`s, then `SdtBlock`s
   in three passes, so a document whose paragraphs and tables interleave loaded with every
   paragraph ahead of every table — the CV's section tables arrived after all the prose. A single
   `Body.ChildElements` walk dispatching per element keeps document order.
2. **`w:gridSpan` reaches the model.** The span was read for column tracking and then thrown
   away: the model cell stayed one column wide, so a spanned cell was laid out, wrapped and
   bordered at one column. `WordCell.ColSpan` now carries it (`Load_ColumnSpan_StaysOnTheCell_
   WithoutPaddingPastTheGrid`).
3. **Padding stops at the grid.** A spanned cell already covers the columns it names; padding a
   short row to the widest row's *cell count* gave that row one column too many and the layout
   split the table into a phantom column. Padding now pads to the grid's column count
   (`Load_ShortRow_IsPadded_ToTheGridColumnCount`). The first rewrite of this loop forgot the
   increment and spun forever — the suite hung for ten minutes before the index was added back;
   the fact above is the pin.
4. **The grid is read whether or not `w:tblPr` is present.** A table carrying a grid and no
   properties lost its column widths; the grid read moved out of the properties gate.
5. **A face is checked against the request.** `SKFontManager.MatchFamily` answers a family that
   lacks the emphasis with its closest face, not null: on a machine without Calibri — and without
   a Carlito italic — a document's italics arrived upright, silently. `SkiaFontResolver` now
   accepts an answer only when its slant and weight match the request, falls through the
   metric-twin chain for the exact face, and keeps the closest face with a recorded substitution
   when nothing installed carries it. The embedded fonts of the exported CV name the faces the
   document asked for, or the substitution that stands in for them.
6. **A table stays inside the text column.** Word scales a grid wider than the content box down
   column by column; the engine had been hanging it over the margin, the contact column clipped
   at the page edge. `TableLayout` scales the stated grid by one factor when the total exceeds
   the content width (`A_stated_grid_wider_than_the_content_is_scaled_down_to_it`).

**The study, for the record.** QuestPDF is a declaration-driven composer: containers and
pagination primitives, layout exactly what you declare. It cannot carry Word's rules for us —
which is why the old exporter hand-computed row heights and line pitches, and every Word rule it
missed became a visible diff. Aspose.Words is a Word layout engine: the page layout model is
built in a conversion step (content pulled into an object graph) and a reflow step (structures
split, merged and arranged into pages), cached until the document is modified, and every output
format — page count, field updates, PDF, XPS, image, print — is a consumer of that one laid-out
model with its own writer. Our engine already has that shape (`BlockLayout` conversion,
`PageComposer` reflow, `SkiaCanvasRenderer` fixed-page draw, one layout per export); the remaining
gap to Aspose is rule-level, not architectural. SkiaSharp contributes the canvas, the font manager
and shaping; it holds no Word layout, so the rules live in our engine and are measured through
Skia — the same division Aspose draws between its layout engine and its per-format writers.

**Validation at this point:** 1011 + 46 tests green; `samples-output` refreshed — the Samples run
re-exported every artifact it writes, and `cv-sectioned.pdf` re-copied from the fixed engine.

## 10. The path to Aspose-class fidelity (remaining slices)

Ordered by visible impact, each a slice of its own against Word as the reference:

1. **Vertical rhythm.** Word's single line spacing carries the font's line gap; §8 recorded that
   Skia's metrics report zero leading for the faces installed here, so a single-spaced line
   stands at ascent+descent and a page that spills in Word stays on one page here. Two sources
   to try in order: the typeface's own line metrics through whatever SkiaSharp exposes, failing
   that a per-family line-height table the way Aspose ships metrics; and paragraph spacing counted
   inside table row heights, which Word includes and `TableLayout` does not.
2. **Widow and orphan.** Word keeps two lines over and two down by default; the composer keeps
   one (`KeepLines` semantics today).
3. **Table autofit.** Word sizes unstated columns from content; stated widths win, otherwise an
   equal split is this engine's stop-gap.
4. **Shaping-aware measurement.** Wrapping sums per-character advances and loses kerning;
   `SKParagraph` / `SKFont.MeasureText` shape a whole word, so break points move to where Word's
   shaper puts them while the line breaker stays ours.
5. **Section chrome.** Per-section headers and footers at a fixed distance from the page edge,
   not the margin band.
6. **The rest, recorded.** The footnote page-bottom area, hyperlink annotations (no Skia PDF
   annotation API), justified alignment, bidi/RTL reordering.

**The rebuild question, answered:** the architecture does not need rebuilding — it is already
Aspose's shape (one laid-out model, per-format writers). What could be rebuilt is the line
wrapper, into a shaping-aware paragraph layout, and the metrics source, into a line-height table;
both are slices 1 and 4 above, not a new engine.

## 11. Task breakdown — closing the gap to Aspose-class layout

Cut along the same seams as §7: each task a slice with its own tests, Word as the reference.
The order is §10's order of visible impact.

### Task 7: Vertical rhythm — line height and spacing inside rows

`Rendering/SkiaTextMeasurer.cs`, `Rendering/SkiaFontResolver.cs`, `Rendering/TextLineLayout.cs`,
`Rendering/TableLayout.cs`, `Rendering/ITextMeasurer.cs` (the seam grows a line-metrics answer).

- Probe what SkiaSharp 4.159 exposes for a face's line metrics beyond `Ascent`/`Descent` — §8
  recorded its `Leading` as zero for the faces installed here. When the line gap is unreachable
  through Skia, a per-family line-height table (family → single-spacing multiplier) applied at
  resolution, the way Aspose ships metrics, recorded where applied.
- A single-spaced line stands at the face's full line height, not ascent+descent; the
  `WordLineSpacingRule` rules (Exactly pins, AtLeast floors, Multiple scales) apply on top of it
  unchanged.
- A table row's height counts each cell paragraph's spacing before and after, as Word's row
  heights do: tallest cell's content + its spacing + the cell margins.
- Tests: line height per rule against the fixed measurer; a row's height with spaced cell
  paragraphs; a reference document's page count against the Word-rendered page of the same file.

### Task 8: Widow and orphan

`Rendering/PageComposer.cs`: Word's default keeps two lines over and two down under
`WidowControl`, not the one the composer keeps today; the keep-group rules are unchanged.
Tests: a paragraph split at the page bottom leaves two lines on the next page.

### Task 9: Table autofit

`Rendering/TableLayout.cs`: when the grid states no widths — or fewer than the columns — Word
sizes the columns from content (the widest unbreakable span per column, bounded by the content
box) instead of the equal split this engine uses as a stop-gap. Stated widths still win, and the
scale-down rule of §9.6 still applies to whatever the grid resolves to. Tests: autofit column
widths on a CV-shaped table; the stated-width and scale-down rules unaffected.

### Task 10: Shaping-aware measurement

`Rendering/SkiaTextMeasurer.cs`, `Rendering/TextLineLayout.cs`: measure whole words and runs
through Skia's shaping (`SKFont.MeasureText` over the shaped text) so kerning and ligatures
enter the advance; the per-character sum remains only as the fragment-splitting fallback. Wrap
break points move to where Word's shaper puts them. Tests: break positions on kerned pairs
("AV", "To") against fixed expectations.

### Task 11: Section chrome and per-section geometry

`Model/`, `Rendering/PageChrome.cs`, `Rendering/PageComposer.cs`, `Rendering/SkiaCanvasRenderer.cs`,
`Serialization/OpenXmlDocxLoader.cs`, `Serialization/OpenXmlDocxSerializer.cs`: today the model
carries document-global chrome and one geometry — the last body-level `w:sectPr` — and every
page flows through it; `WordSection` is a bare break marker. Word carries geometry and chrome
**per section**: each `w:sectPr` states its own `w:pgSz`/`w:pgMar`, and a document may mix
portrait and landscape sections, each with its own chrome. The section break element gains the
geometry and chrome of the section it ends; the loader reads every `w:sectPr` (the body-level
one and the section-start ones); the composer resolves a geometry per page from the section the
page belongs to, and each canvas is begun at its own page's geometry — Skia places no limit
here, the pages are begun per page anyway. Chrome is drawn at a fixed distance from the page
edge (Word's header-from-edge), not centred in the margin band. Tests: a two-section document
mixing portrait and landscape paginates with each section's geometry, chrome and page size on
its pages.

### Task 12: Validation against Word

The eyeball comparison as a standing check: the `samples-output` reference documents exported and
PNG-previewed; page count, line pitch and table geometry compared against the Word-rendered page
of the same file; every remaining diff recorded in the §9 style, not papered over.

**Definition of done for the whole arc:** a reference document exported from FluentDocx paginates,
spaces and tables like the Word page of the same file — same page count, same line breaks, same
table geometry — with every remaining diff recorded, not silent.

---

## 12. Task 7 built (2026-12-09): the line gap was reachable after all

**The probe corrected §8.** §8 recorded that Skia's metrics report zero leading for the faces
installed here, and drew a per-family line-height table from it. SkiaSharp 4.159's binding does
expose the line gap — `SKFontMetrics.Leading` — and the probe reads it off the real faces: Carlito
at 11 pt stands 8.25 up, 2.75 down and 2.43 of gap, a 13.43 pt single-spaced line, the 1.22 em
Word shows for Calibri; Arial at 12.65, its 1.15 em. The line-gap source is Skia's own metrics;
the family table is not needed and was not built.

**The seam grew the answer.** `ITextMeasurer` answers `MeasureLineHeight` — the face's full line
height, the three metrics together. `SkiaTextMeasurer` returns them from `SKFontMetrics`; the
deterministic test measurer grows an optional line-gap em, default zero, so every height test
already in the suite pins the same numbers it pinned before.

**The line stands at the full height.** `TextLineLayout` takes the natural height from
`MeasureLineHeight` instead of ascent plus descent; the baseline stays at the tallest face's
ascent and the line-spacing rules scale, pin or floor the result unchanged. A single-spaced line
is now as tall as Word's, and a page that spills in Word spills here.

**The row carries the spacing with the lines.** Word's row height includes each cell paragraph's
space before and after; `TableLayout` sums them into the cell's content height, and the cell's
paragraph block carries its spacing the way the body's does.

**Validation at this point:** 1014 + 46 tests green; three new facts pin the gap on the line, the
spacing in the row, and the measurer's line height against ascent plus descent. Total line
coverage 97.98% (gate ≥ 95%); the touched classes: `TextLineLayout` 98.5% line / 96.0% branch,
`TableLayout` 99.6 / 92.2, `SkiaTextMeasurer` 100 / 100, `SkiaFontResolver` 90.6 / 86.4,
`OpenXmlDocxLoader` 94.7 / 76.0 — the loader's branches are its defensive per-element catches,
the same spread earlier slices recorded.

## 13. The third eyeball comparison (2026-12-10 → 11): the CV, closed and recorded

The reference CV (`BADIS_Bacem_CV_2025-2.docx`) side by side with Word and with the engine's own
exports found six diffs. Each is closed, each pinned by a test, each recorded here the way §8 and
§9 record theirs. Merged through PR #7.

1. **The paragraph border was load-side only.** The rule that stands before a section heading is a
   `w:pBdr`, not a table border: the loader read it, the serializer wrote it back — the `.docx` was
   right all along — and the Skia renderer never painted it. `ParagraphBlock` now carries the
   stated sides and the renderer draws them as the box around the text, top where the paragraph
   begins, bottom where it ends, sides on every placement a split paragraph owns.
2. **The blank lines were gone.** A text-less line stood at zero height; Word stands it at one
   line of the paragraph mark's face under the paragraph's spacing rule. `TextLayoutOptions`
   carries the mark face (`EmptyLineFont`) and `LineMetrics` applies the rule to it, so the blank
   lines between sections stand where Word shows them and the pages carry the same rhythm.
3. **The list indent was the engine's convention, not the document's.** Word gives a list its
   indent from the numbering level; the engine hardcoded a quarter inch. The load now reads the
   level's `w:ind` per (`numId`, `w:ilvl`) into `WordListItem.LeftIndent/HangingIndent`, and the
   renderer's hanging geometry follows it.
4. **The tab stops were relative, Word's are absolute.** A stop is a position in the text column;
   the advance counts from the line's origin. On a hanging first line the old reading landed the
   tabbed text at origin + stop — the marker and its text pulled apart. The stop is now converted
   into the advance's frame before it places anything.
5. **The lone page break placed a mark line.** A paragraph whose whole content is `w:br
   w:type="page"` ends the page and, in Word, leaves nothing behind; the composer stood its mark
   line at the top of the next page and the page carried one line less than Word's. An inkless
   page-break paragraph now places nothing.
6. **The round trip flattened the list.** Every level was written back as level 0 with one glyph —
   the saved document showed a black square where the source showed the Symbol bullet.
   `WordListItem.IndentLevel` travels, and the serializer writes one numbering level per level
   used, with Word's template glyphs: the Symbol bullet, the Courier New circle, the Wingdings
   square.

**Validation at this point:** 1075 + 57 tests green; total line coverage 97.5% (gate ≥ 95%). The
page-map probe read the exported CV's baselines and marker positions off the PDF: the section rule
draws, the blank lines stand, the levels sit at 36/72/108 pt and the tabbed text at the stops.

**Still open, from §10 and from this comparison:** the p2/p3 boundary of the CV has not been
re-measured after the page-break fix — if it still differs by one bullet, the cause is the wrap
parity of §10.4 (shaping-aware measurement), not pagination; section chrome (task 11), widow and
orphan (task 8), table autofit (task 9) and the footnote page-bottom area remain later slices.

## 14. Task 10 built (2026-12-11): shaping-aware measurement and draw

`SkiaSharp.HarfBuzz` 4.159.0 + `HarfBuzzSharp` 15.0.0.100 joined the allowed-deps table (amended
2026-12-11): the same HarfBuzz engine Aspose.Words bundles behind its layout seam. Aspose hides it
inside its own binary; in .NET it arrives through the two official SkiaSharp companion packages at
the matching version line.

**What the probes found, in the order they were found:**

1. `SKFont.MeasureText` does not shape — whole == per-char sum on every face tested, the macOS
   faces expose no kern data (`HasGetKerningPairAdjustments=False`), and the `DrawText` path does
   not kern (one-call vs two-call ink diff 0.00). The engine was self-consistent; shaping simply
   was not there.
2. `SKShaper` shapes: Arial "AV" 13.88 pt shaped vs 14.67 unshaped, "ffl" 8.36 vs 8.56 (the
   ligature fires), ~0.9 µs a call — cheap enough to shape every prefix the layout measures.
3. HarfBuzz is not additive across splits: "A B" ≠ A + space + B (−0.60 pt on Arial, −0.19 on
   Times; the adjustment is font- and pair-specific, sub-point). The shaping unit therefore has to
   be the unit the renderer draws — a fragment — and the layout has to advance by the fragment's
   own prefix marginals, which telescope to its shaped width.
4. **The PDF backend does not round-trip a shaped run's text.** `DrawShapedText` into an
   `SKDocument`: on the Carlito face a kerned pair extracts as a NUL ("navette" → "nave\0e") and
   a ligature extracts as the ligature character (ﬁ) on every face. The CV fidelity test caught it
   at once — 18 of 33 lines "missing" from the PDF that was on screen correct.

**What changed:**

- `SkiaTextMeasurer.MeasureWidth` is the shaped width (HarfBuzz) plus the tracking step per
  character — one path, so the layout's marginals and the seam's width agree whatever the tracking.
- `SkiaFontResolver` owns a per-typeface `SKShaper` cache, disposed with the typefaces.
- `TextLineLayout` advances by the marginal prefix advances of the open fragment's text; the
  space and word lookaheads shape in the context the renderer will draw them in (the first
  same-face group continues the open fragment, a face change inside a word shapes standalone).
  The per-character sum is gone from the Skia path; the deterministic measurers degenerate to it
  exactly, so every pre-existing wrap test still pins the same geometry.
- `SkiaCanvasRenderer` draws every text — fragments, watermark, chrome — one glyph at a time at
  its shaped marginal position. The ink and the geometry agree to the glyph and the PDF text
  extracts clean. **The ligature glyph is the recorded cost**, the same family of cost as the
  tracking path's: positions and advances are shaped, the glyphs are drawn whole. A raster
  preview loses the ligature ink too, so the preview and the PDF agree.
- A pre-existing tracking double-count fixed on the way: the renderer added the tracking step on
  top of the seam's width, which already carries it — tracked glyphs spread wider than the layout
  counted, and the underline fell short of the last glyph.

**Validation:** six tests new — four deterministic (a kerning measurer whose pair advances are the
pair's whole number; the break positions pinned against fixed expectations: the same 23 pt box
keeps "AV AV" whole under shaping and breaks it additive, the same 24 pt box cuts "AVAVAV" at the
fifth character shaped and the fourth additive) and two on the real seam (a kerned pair and a
ligature both measure narrower than their characters' sum). 1084 tests green; line coverage 97.5%
(gate ≥ 95%).

**Still open:** the p2/p3 boundary re-measurement of §13 — the wrap parity this task targeted —
belongs to task 12's validation; section chrome (task 11), widow and orphan (task 8), table
autofit (task 9) remain.

## 15. Task 8 built (2026-12-11): widow and orphan

`PageComposer` kept one line over and one down; Word's default keeps **two and two** under its
widow control. `PlaceParagraph` now runs every split through `AdjustSplitForWidowOrphan`:

- a split that would leave one line at the top of the next page (a widow) pushes the split up so
  two lines go down — when the paragraph affords it;
- a split that would leave one line at the bottom of this page (an orphan) moves the whole
  paragraph when it is the first run and it fits a blank page;
- a paragraph that cannot afford two and two — too short to split, or taller than a page — splits
  as the line-level flow made it: content Word cannot keep, Word places anyway.

The keep-group rules are unchanged; the groups' members split under the same control. The model's
`WordParagraph.WidowControl` flag round-trips but does not yet gate the composer — the task's
scope is the composer, and Word's default is the rule implemented; gating on a document that
turns the control off is a later refinement.

**Validation:** the 3/1 split pin became 2/2, three tests new (orphan moves whole, too-short-to-
split moves whole, taller-than-a-page splits naturally with the widow control still pulling its
reachable splits). Suite green: 1085 + 57; line coverage 97.5% (gate ≥ 95%).

## 16. Task 9 built (2026-12-11): table autofit

The equal split was a stop-gap; Word sizes a column from its content when the grid states no
complete widths. `TableLayout` now resolves the grid in two steps: the stated widths when the
table states exactly as many as the grid has columns, else an **autofit** — the widest
unbreakable span (the longest word's advance in the cell's resolved runs, an image's stated
width) per column, plus the cell margins, scaled down by the §9.6 rule to whatever the box
offers. Stated widths still win; the scale-down rule now reaches whatever the grid resolves to.

Bounded honestly, recorded here:

- a merged cell's span divides equally across the columns it covers;
- a column no content touches stands at its margins alone — the way Word's collapsed empty
  column does;
- a nested table states no span of its own; its autofit runs when the cell lays it out;
- the column is sized for the word to fit exactly, and a float subtraction can leave the
  content an ulp short — the word the column exists to hold would wrap. A billionth of a
  point of slack (`AutofitSlackPt`) guarantees the fit; it is invisible at any zoom. The
  suite caught it: three height/alignment pins failed on a wrapped "ab" before the slack
  went in.

**Validation:** the two equal-split pins became autofit pins (the content-sized column, the
CV-shaped two-column table, the scale-down reaching the autofit, the empty column at its
margins); stated-width and stated-scale-down pins untouched and green. Suite green: 1088 + 57;
line coverage 97.5% (gate ≥ 95%).

## 17. Task 11 built (2026-12-11): section chrome and per-section geometry

Word carries geometry and chrome **per section**; the model carried one document-global
statement and every page flowed through it. Now:

- `WordSection` carries the geometry and the chrome of the section it **ends** — page size,
  margins, the header/footer distances, and the section's own header and footer content —
  cloned through `ApplyTo` like any element.
- The **loader** reads every `w:sectPr`: a section-start one becomes a `WordSection` in the
  stream after the paragraph that carries it, its references resolved to their parts and
  their text and PAGE/NUMPAGES fields read into the model's page content (the field's state
  runs across the paragraph's runs — begin, instruction, separate, cached value and end each
  stand in a run of their own, the way Word writes them). The body-level one keeps feeding
  the document-global statement, now with the chrome distances (`w:pgMar/@w:header`,
  `@w:footer`) it never read before.
- The **composer** resolves the geometry and chrome per page: a `PageBreakBlock` carries the
  section it opens, `LaidPage` stamps the box and chrome its page was composed in, and a
  section that states none keeps what the flow has — Word's inheritance, side by side.
- The **exporter** splits the elements at every break, lays each range out at its own
  geometry (one `BlockLayout` instance, counters carrying over the break the way Word
  carries them), and begins every canvas at its own page's geometry — Skia places no limit
  here, the pages are begun per page anyway.
- The **renderer** draws chrome at its fixed distance from the page edge — Word's
  header-from-edge, the header's text top at the header distance, the footer's text bottom
  at the footer distance — not centred in the margin band.
- The **serializer** writes each break's own `w:pgSz`/`w:pgMar` when its section states any,
  a section that states its own chrome gets parts of its own (deterministic ids, E.0), and a
  section that states none shares the document's — the same id on every break, so the
  chrome repeats the way Word's does. A section that states both sizes is oriented by them
  (w > h is landscape); one that states neither keeps the document's orientation.

**Bounded honestly, recorded here:** a header's paragraphs flatten into the model's single
alignment and item list (Word states one alignment for a whole header in practice); a
section's chrome falls back to the document-global one, not Word's previous-section
inheritance across loads; runs nested inside a header hyperlink are not read.

**Validation:** nine tests new — the composer's break-carries-geometry-and-chrome and bare-
break-keeps-the-section, the geometry's default and stated chrome distances, the renderer's
chrome-at-fixed-distance ink bands, the exporter's mixed-orientation page sizes and per-
section chrome, and the loader's full section-setup round trip plus the document-global
distances. Suite green: 1097 + 57; line coverage 97.5% (gate ≥ 95%).
