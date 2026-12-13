# v7 §G.5 — The font-metrics table: a plan, and the reason it is not code yet

**Date:** 2026-12-13. **Status:** planned, not built. **Branch:** `feature/g1-pdf-to-docx`.

Phase G §23 closed with "closing it needs a per-face line-metrics table maintained against
Word's renderings … a plan of its own, not a task inside this phase." This is that plan. It
re-reads the measurements §19–§23 took, and it reaches a different conclusion about what the
table is *for* than §23's closing paragraph does — because §21 already corrected the reading
this one is built on, and the correction was not carried forward.

---

## 1. The question

The Skia PDF engine and Word disagree about where ink goes. Phase G §22 re-measured the whole
reference CV at 300 dpi and pixel-diffed it against Word's pages: **mean 6.34 %**, no page
below 1.78 %, two above 11 %. Every defect that had a bounded cause is fixed — the bullet
markers (§19), the break's line box (§20), the border weight `w:sz` and the border spacing
`w:space` (§21). What is left is one problem in three forms (§21's closing list):

1. **The page-start baseline.** Skia's ascent for a face places the first baseline a fraction
   of a point from Word's. Invisible per line; enough to flip the borderline fit at the page
   bottom, which is what cascades p13.
2. **The break-face line box.** The CV's leading breaks stand their blank lines at Arial
   Unicode MS 11 pt, and Skia's line box for that face stands short of Word's by ~15 px per
   gap. Every face the CV names is installed, so this is the face's own metrics, not a
   substitution.
3. **The advances and the antialiasing** that make up the bulk of the mean.

## 2. What the measurements already settled

**Line pitch already matches Word, to the pixel.** §21 measured it from both sides' PNGs at
300 dpi: Trebuchet MS 12 pt stands at a median 58 px (13.92 pt) on p2, Arial 11 pt at 53 px
(12.72 pt) on p12 — the engine and Word agree on both faces. §21 records the earlier reading
explicitly: *"The earlier reading ('Skia's line metrics stand short') is wrong and is corrected
here."*

**Skia's vertical metrics are the face's `hhea` box.** §23 parsed the installed faces' tables
and compared them with `SKFont.GetFontMetrics`: Arial Unicode MS `hhea` ascender 2189 / 2048
upem × 11 pt = 11.7573 pt, precisely what the seam reports; descender 555 → 2.9810 pt,
likewise; Trebuchet MS descender 455 → 2.6660 pt, likewise. The gap is zero for both.

**Word's numbers are in no table.** §23 checked the alternatives: for the faces the CV names,
`hhea` and `OS/2 usWin*` are *identical* (ascender 1923 / 2189, descender 455 / 555), so
switching between them moves nothing; `OS/2 sTypo*` is *smaller* (1510 / 1491), which would
raise the line, not lower it. There is no alternate table whose numbers are Word's.

**The tables are not reachable through Skia at all.** `SKTypeface` exposes no path, font-data
or table accessor — every candidate probed and absent (§23).

## 3. The inconsistency this plan corrects

§23's closing paragraph asks for "a per-face line-metrics table". A line-metrics table is a
table of **line height** — and §21 established that line height already matches Word to the
pixel. A table of line heights would therefore change nothing: there is no line height to
correct.

What the two surviving vertical forms actually are:

- The **page-start baseline** is an **ascent** difference, not a height difference. The pitch
  is right; the *split* between ascent and descent-plus-leading is not. Word stands the first
  baseline ~0.5 pt lower than the `hhea` ascent does.
- The **break-face line box** is a per-face height difference for one face — Arial Unicode
  MS — which §21's pitch measurement did not cover (it measured Trebuchet MS and Arial).

So the table, if it is built, is a table of **per-face ascent corrections and per-face line
boxes for the faces that need them** — not a line-height table. That is a narrower and more
honest statement of the fix, and it is the statement this plan carries.

## 4. What §G.4 changed, and what it did not

§G.4 (2026-12-13) made the package ship **Inter** — four static TTFs under `FluentDocx/Fonts/`,
embedded as resources, resolved ahead of the system's families.

It removes one obstacle and leaves the other standing:

- **Removed:** §23 noted that a table-selection fix "would have to locate the font file on
  disk by family name (a heuristic …) and parse it". For a family the package *ships*, the
  bytes are in-process already — no disk heuristic, no font-file dependency on the rendering
  seam. `BundledFonts` holds them.
- **Not removed:** §23's third finding. Word's numbers are not derivable from any font table
  the faces carry, so reading the tables — however reachable — cannot produce them. Bundling
  helps only if the numbers are **measured**, not read.

§G.4 also does not help the CV: the reference document names Trebuchet MS, Arial and Arial
Unicode MS, none of which the package ships.

## 5. The real blocker: the ground truth is not in the repo

Every measurement above was taken against **Word's page renderings**. The repo holds none:

- `samples-output/` and `TestResults/CvStudioSample/` carry the CV as `.docx` and as the
  engine's own `.pdf`. The only PNGs anywhere in the tree are Skia's own output.
- The harness that produced the comparison was **deleted on purpose** (Phase G §23 housekeeping):
  `CvFidelityTests.Docx_into_the_pdf` / `Docx_into_the_docx` wrote to fixed absolute paths
  under the author's Downloads — pre-existing on main, not portable to another machine or CI.
- `CLAUDE.md`'s hard constraints forbid the automation that would replace it: *"no external
  system binary (no LibreOffice/`soffice`, no Word/COM)."*

So the measurement loop is **inherently manual**. A human renders the reference in Word,
exports the pages, and the table is corrected against them. That is not a code problem and no
slice of code closes it — which is the honest reason this has been open by decision rather
than by oversight.

## 6. What a table would close, and what it would not

| Residue form | A per-face table closes it? |
|---|---|
| Page-start baseline (ascent split) | **Yes** — an ascent correction per face |
| Break-face line box (Arial Unicode MS) | **Yes** — a line box per face that needs one |
| Advances and antialiasing | **No** — shaping and rasterisation, not metrics |

The third is the bulk of the 6.34 % mean. A table would not take the mean to zero, and a plan
that promised it would be lying. What a table could plausibly do is stop the *cascade* — the
p13 shift is a borderline fit flipping on a sub-point difference, and a correct first baseline
is what stops it flipping.

## 7. A bounded first slice — and why there isn't one

The obvious candidate is a constant page-start nudge: §23 measured Word standing its first ink
at rows 304 (p1), 305 (p11), 304 (p12) and 357 (p13) at 300 dpi, about 2 px (0.48 pt) below
the engine's first baseline, and 304/305/304 is near-constant across a page.

It is rejected, for three reasons:

1. **0.48 pt is sub-pixel at 96 dpi.** It cannot be seen on screen, and it cannot be verified
   without the 300 dpi ground truth that is not in the repo.
2. **It was measured on one document, in one face.** A constant derived from four pages of one
   CV is a guess about every other document, and a wrong guess regresses pages that are correct
   today.
3. **§21 already showed the offset does not accumulate.** The pitch is identical, so the
   difference is a fixed start, not a drift — a nudge would be papering over a fit that flips
   on a hair, not fixing the cause.

## 8. What closing it would require

In order, and the first two are not code:

1. **A reference rendering, committed.** The product owner renders the reference CV in Word at
   300 dpi and commits the pages (or a hash-pinned archive of them) to the repo. Without this
   nothing below is verifiable.
2. **A measurement harness that reads them** — the one §23 deleted, rebuilt to take its ground
   truth from the repo rather than from a fixed path under a home directory, and to report
   per-page diff without writing artefacts anywhere outside the test project.
3. **The table.** Keyed by the family the resolver *actually resolved* — not the family the
   document names, because Calibri resolves to Carlito and the substitution is recorded
   (§9.5) — holding an ascent correction and, for faces that need one, a line box. Held as a
   package resource beside the fonts, so a bundled family and a corrected family are maintained
   in one place.
4. **The seam.** `SkiaTextMeasurer.MetricsOf` is the one place the engine's vertical numbers
   come from a real text engine; `VerticalMetrics(Ascent, Descent, Leading)` with
   `LineHeight => Ascent + Descent + Leading` is what the layout consumes. A correction applies
   there and nowhere else, so the geometry and the ink stay one set of numbers.
5. **A gate.** The per-page diff must not regress on any page the reference covers.

## 9. Recommendation

**Leave open by decision.** The cost is a manual, Word-dependent maintenance loop — forbidden
to automate by the hard constraints — for a residue whose largest component (advances and
antialiasing) no metrics table can close. The two components a table *would* close are a
sub-point first baseline and one face's line box.

If the product owner wants it pursued, the first step is not code and not a slice: it is
**committing a Word rendering of the reference document**. Everything after that — the harness,
the table, the seam, the gate — is buildable once that exists, and this plan is written so it
can be picked up without re-deriving any of it.

---

## 10. Record

| | |
|---|---|
| 2026-12-13 | Plan written. Re-read §19–§23 and the measurer. Found that §23's closing paragraph asks for a line-metrics table while §21 had already established that line height matches Word to the pixel — the table is for ascent corrections and per-face line boxes, not line heights. Found that the ground truth is not in the repo and cannot be automated under the hard constraints. No code written; no bounded slice found. |