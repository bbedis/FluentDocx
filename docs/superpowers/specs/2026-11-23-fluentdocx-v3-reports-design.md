# FluentDocx v3 — From document to report

Date : 2026-11-23
Statut : en attente d'approbation (suite de v2 slice 1, `2026-11-22-fluentdocx-v2-headers-footers-design.md`;
roadmap « Phases suivantes (v2+) » de `2026-11-20-fluentdocx-design.md`).

> This is the **v3 milestone** of the roadmap — "from document to report." v1 (build-from-zero) and
> v2 slice 1 (sections / headers / footers / `PAGE`-`NUMPAGES`) are green. v3 turns the library from a
> toy into the thing people actually use to generate **reports, invoices, letters, certificates**.
> Every feature below is **additive** on the in-memory model and dual-serializable on the existing two
> backends (`DocumentFormat.OpenXml` → `.docx`, `QuestPDF` → `.pdf`), with **no new dependency** and
> **no change to the v1/v2 public API**. Features are grouped into slices so v3 ships incrementally,
> the way v2 slice 1 did.

## Intent & why

v1/v2 can *produce a document*; v3 makes it a **report**. People generate reports, invoices, letters,
and certificates. The current model stops at plain text + bare tables + document-global
headers/footers — not enough to compete with, and stay independent of, Aspose.Words / Xceed DocX.
v3 adds the **formatting richness**, **media**, and **bulk generation** that real documents need,
while keeping the independence rule (only `DocumentFormat.OpenXml` + `QuestPDF`).

Evidence (competitor feature lists, 2026-11-23):
- **Aspose.Words for .NET** (paid, *feature inspiration only*): styles/borders/shading, section
  geometry, charts, images, **mail-merge from data sources**, protection/encryption/signatures,
  merge/split/compare, batch conversion.
- **Xceed DocX** (`docx` on NuGet, **6.6M downloads**, community license): styling, pictures,
  sections, headers/footers, charts, **lists, hyperlinks, tables, joining documents, template
  application, search-and-replace**. Deps: SkiaSharp + `System.IO.Packaging` — both outside our
  allowed set, so their *capabilities* are the target, not their *dependencies*.
- **python-docx** (the "common gaps" signal): has styles/tables/images/comments/hyperlinks/metadata
  but **no charts, no TOC, no fields, no mail-merge, no PDF** — exactly the recurring complaints.

## Goals

- **Core** — rich multi-run text (color/alignment/spacing), named **styles**, document **metadata**,
  **tables v2** (borders/shading/column widths/repeat-header/cell-merge), **images**, **hyperlinks**,
  **bulleted/numbered lists**.
- **Headline** — **mail-merge / template engine** (`{{X}}` fragmented across runs, loops/repetition,
  per-record render) + **async I/O** + **batch** rendering.
- **Stretch** — table of contents, watermark, per-section orientation/size, PDF password.
- Both serializers render every core/headline feature. No new `PackageReference`. v1/v2 API unchanged.

## Feature tiers (prioritized: demand × feasibility on OpenXml + QuestPDF)

**Core** (high demand, S–M effort, unblocks styled reports):
1. Rich multi-run text: color, alignment, spacing (the v1 "run-based" design, applied to body).
2. Named **styles** (paragraph/character style registry) + document **metadata**
   (author/title/subject/keywords/created/modified).
3. **Tables v2**: borders, cell shading, column widths, vertical-align, repeat-header-row, cell merge.
4. **Images** (inline, with width/height; path or bytes).
5. **Hyperlinks** (external URL + internal anchor).
6. **Lists** (bulleted / numbered).

**Headline** (the biggest value + the biggest performance story):
7. **Mail-merge / template engine** — `{{X}}` tokens that may be **fragmented across runs**, with
   loops/repetition and per-record rendering (build once, render many).
8. **Async I/O** — `SaveAsync` / `SaveAsAsync` / `SavePdfAsync`.
9. **Batch** rendering (the bulk path for #7: N records → N documents, optionally in parallel).

**Stretch** (v3.5, ship if the core lands clean):
10. **Table of contents** (from headings).
11. **Watermark** + **per-section orientation/size**.
12. **PDF password** protection.

**Deferred (post-v3, documented here so they are known gaps, not forgotten):**
- **Charts** — high demand but heavy, and **blocked on the PDF side** under the dependency rule
  (QuestPDF has no native chart module; a chart package would break "only OpenXml + QuestPDF").
  Docx-side chart parts (OpenXml) are a separate, large effort. Defer entirely.
- **RTL / bidi + font embedding** (Arabic/Persian/Hebrew) — feasible in **docx** (`w:bidi`, font
  parts) but **risky in QuestPDF PDF** (bidi text layout). Gate on real demand; do not assume.
- **Comments / tracked changes / revisions / digital signatures / form fields** — low demand for a
  from-scratch generator; defer.

## Non-goals / deferred (documented limitations)

- No pixel-identical Word rendering, no faithful arbitrary-`.docx`→PDF conversion (we render *our*
  model only), no charts in PDF, no RTL in PDF, no tracked changes — all unchanged from v1/v2, now
  explicitly carried forward.
- **Cell *row*-spanning (vertical merge)** — docx `w:vMerge` is doable but QuestPDF has no clean
  rowspan primitive; defer rowspan, ship **col**span (horizontal) only in v3.
- **Per-section PDF geometry** — QuestPDF is global-per-page (a v2-documented gap); per-section
  size/orientation is **docx-only** in v3, PDF stays document-global.
- **Full numbering engine** (multi-level, restart, custom formats) — v3 ships flat bullets/numbers;
  a real `numbering.xml` engine is a later slice.
- **Internal/anchor hyperlinks in PDF** — QuestPDF internal-jump links are limited; ship external
  links in both, internal links **docx-only** for v3.

## Anti-goals (what would make this a failure even if it compiles)

- A `.docx` Word cannot open, or whose colors/borders/tables look broken.
- A PDF whose rich text, table borders, or images are missing or escaped garbage.
- A new `PackageReference` (the dependency rule must still hold: only OpenXml + QuestPDF).
- An API that leaks `DocumentFormat.OpenXml.*` or `QuestPDF.*` types to the caller.
- A change to the v1/v2 public API, or `WordDocument.Elements` ceasing to be the flat
  `IReadOnlyList<WordElement>` (everything stays additive).
- Mail-merge that mishandles `{{X}}` split across runs (the #1 pitfall from the v1 design doc) —
  tokens **must** be reconstituted across all runs before replacement.

## Constraints (unchanged from v1/v2)

- TFMs: `net8.0;net9.0;net10.0`.
- Dependencies ONLY: `DocumentFormat.OpenXml` (MIT, `3.5.1`) + `QuestPDF` (community license,
  `2026.9.2`). No other `PackageReference`. (Benchmarking tools, e.g. BenchmarkDotNet, are
  **test-only** in `FluentDocx.Tests`, never in the product package.)
- Cross-platform, no P/Invoke, no COM, no system binary.
- Public surface = the in-memory model; no OpenXml/QuestPDF types leak.
- No `System.Drawing` (avoids a Windows-leaning package); colors use a small internal `WordColor`.
- I/O: synchronous stays; **async is additive** (`*Async` methods), not a replacement.
- Verify the dependency rule after **each** slice: `dotnet list package -r net8.0 --project
  FluentDocx` must show only the two deps.

## Architecture (additive on the model)

The in-memory model remains the single source of truth. v3 only **adds** element types and element
members; the two serializers learn to render the new shapes; the `WordDocument` entry point grows
additive members.

```
WordDocument (fluent entry point, returns `this`)
  ├── body elements (flat `Elements` list, additive):
  │     WordParagraph (+ runs, style, alignment, spacing, color)
  │     WordTable    (+ borders, shading, column widths, repeat-header, cell-merge)
  │     WordImage    (new)
  │     WordList / WordListItem   (new)
  │     WordHyperlink (new)         / runs may carry a hyperlink
  │     WordSection  (v2)
  ├── document-global Header / Footer : WordPageContent   (v2)
  ├── Styles : WordStyle registry            (new, document-level)
  ├── Properties : WordProperties            (new, document-level: author/title/…)
  ├── Template / Merge context               (new, headline)
  │
  ├── IDocxSerializer  →  DocumentFormat.OpenXml  →  .docx
  └── IPdfExporter     →  QuestPDF               →  .pdf
```

The model is **run-based** for body text from v3 on: `WordParagraph` gains an ordered sequence of
`WordRun`s (each: text + formatting + optional hyperlink/image). A single-run paragraph is the
degenerate case that today's `WordParagraph.Text` + `Bold/Italic/FontSize/FontName` keep producing,
so **v1/v2 code is unaffected**. Headers/footers already use this item-sequence shape (`WordPageContent`);
v3 generalizes it to body paragraphs. This is the same decision the v1 doc made ("run-based so the
template engine is additive, not a rewrite of both serializers") — v3 is where the template engine
actually lands.

## Per-feature dual-serialization map (the crux)

| Feature | Open XML SDK (`.docx`) | QuestPDF (`.pdf`) | Effort |
|---|---|---|---|
| Rich runs (bold/italic/size/color) | `w:rPr` (`w:b`, `w:i`, `w:sz`, `w:color`, `w:rFonts`) | `TextStyle` (Bold/Italic/FontSize/FontColor) | S |
| Paragraph alignment + spacing | `w:pPr` (`w:jc`, `w:spacing` before/after/line) | `.Align*()` / `DefaultTextStyle` Leading | S |
| Named styles | `styles.xml` part + `w:pStyle`/`w:rStyle` | resolve style → inline `TextStyle` (no native style object) | M |
| Metadata | `core.xml`/`app.xml` (author/title/subject/keywords/dates) | PDF Info dict via `SetOptions(o => o.Metadata = …)` | S |
| Table borders / shading / widths | `w:tblBorders`, `w:shd`, `w:tblGrid` + `w:tcW` | `Table(…).Border / .Background / .ColumnWidth*` | M |
| Repeat header row | `w:tblHeader` on header cells | `.RepeatHeader()` / repeated header rows | M |
| Cell **col**-span (merge) | `w:gridSpan` + `w:tcMerge` | colspan via table layout (rowspan deferred) | M/H |
| Hyperlink (external) | `w:hyperlink` + external relationship | `Link(url)` | S |
| Hyperlink (internal/anchor) | `w:anchor` + bookmark start | internal jump — **docx-only** (defer PDF) | M |
| Image (inline) | `ImagePart` + `w:drawing`/`w:blip` | `Image.FromBytes(…)` | M |
| Lists (bulleted/numbered) | `numbering.xml` (abstractNum/num/levels) + `w:numPr` | manual bullet/number prefix or QuestPDF lists | M/H |
| Mail-merge / template | replace tokens **across runs**; loop = repeat a block | same model → QuestPDF | H |
| TOC | `TOC \o "1-3"` field (Word updates on open) | build a real TOC from collected headings | M |
| Per-section orientation/size | `w:sectPr` page geometry per section | **global-per-page gap** — docx-only | H/defer |
| Watermark | full-page background drawing/image | `page.Background()` | M |
| PDF password | n/a (docx "protection" is weak) | `SetOptions(o => o.Password(…))` — **PDF-only** | S |

## Model shape (proposed public API — additive; signatures to finalize in the slice plans)

```csharp
// ---- Rich text: body paragraphs become multi-run (v1's run-based design, now in the body) ----
public sealed class WordColor { static WordColor FromHex(string hex); /* named: Red, … */ }   // no System.Drawing
public sealed class WordRunBuilder                 // like WordPageContentBuilder
{
    public WordRunBuilder Text(string text);
    public WordRunBuilder Bold();  public WordRunBuilder Italic();
    public WordRunBuilder FontSize(double pts);  public WordRunBuilder FontName(string name);
    public WordRunBuilder Color(WordColor color);
    public WordRunBuilder Hyperlink(string url);   // this run becomes a link
}
// Back-compat: single-run helpers stay. New overload adds rich runs.
public WordDocument AddParagraph(string text);                  // unchanged (single run)
public WordDocument AddParagraph(Action<WordRunBuilder> cfg);   // new: multi-run
public WordParagraph Align(WordAlignment a);
public WordParagraph SpacingBefore(double pts);  public WordParagraph SpacingAfter(double pts);

// ---- Styles + metadata (document-level, additive members on WordDocument) ----
public WordDocument Style(string name, Action<WordStyle> configure);
public WordParagraph UseStyle(string name);
public WordDocument Properties(Action<WordProperties> configure);   // author/title/subject/keywords/created/modified

// ---- Tables v2 (additive on WordTable / WordCell) ----
public WordTable RepeatHeader();
public WordTable ColumnWidth(double width, WordWidthUnit unit);    // or percentage
public WordTable Borders(WordBorder style, WordColor? color);
public WordCell  Shade(WordColor color);
public WordCell  AlignVertical(WordVerticalAlignment v);
public WordTable AddRow(Action<WordRow> configure);                // enables cell col-span; string[] overload kept

// ---- Media + lists ----
public WordDocument AddImage(string path, double? width, double? height);
public WordDocument AddImage(byte[] data, string format, double? width, double? height);
public WordDocument AddHyperlink(string text, string url);
public WordDocument AddBullet(string text);
public WordDocument AddNumber(string text);

// ---- Headline: mail-merge / template + async ----
public WordDocument Merge<T>(IEnumerable<T> records, Action<T, WordDocument> perRecord, string outputDir); // N → N docs
// Template tokens {{X}} resolved across runs (reconstitute first), with loop support.
public Task SaveAsync();  public Task SaveAsAsync(string path);  public Task SavePdfAsync(string path);
```

Usage (mail-merge — the headline):

```csharp
WordDocument.Create()
    .AddParagraph(p => p.Text("Facture N° ").Hyperlink(...).Bold().Text(invoice.Number))  // illustrative
    .Merge(invoices, (inv, doc) =>
        doc.AddTable(t => t.AddRow(inv.Customer, inv.Amount.ToString())))
    .SavePdf($"invoices/{guid:N}.pdf");   // one document per record
```

## Builder decisions (my calls, to validate)

1. **Multi-run body, back-compat preserved.** Keep `WordParagraph.Text` + flat `Bold/Italic/FontSize/FontName`
   for the common single-run case (a single `WordRun`); add `AddParagraph(Action<WordRunBuilder>)` for rich
   runs. Runs become the underlying representation; single-run is the degenerate case. No v1/v2 break.
2. **`WordColor`, not `System.Drawing.Color`.** A small RGB + named + `FromHex` type — avoids a
   Windows-leaning package and keeps the dependency rule clean.
3. **Styles = a document-level registry** (`Style(name, cfg)` + `p.UseStyle(name)`); in PDF a style
   **resolves to an inline `TextStyle`** (QuestPDF has no native style object). Last call per name wins.
4. **Metadata via `Properties(cfg)`**; PDF metadata through QuestPDF's options. Both serializers read the
   same `WordProperties`.
5. **Tables v2 is additive** cell/table config; `RepeatHeader()` marks the first row; column widths via
   `ColumnWidth` (points or %); **col-span** through the `AddRow(Action<WordRow>)` overload. **Rowspan deferred.**
6. **Images dedup by content hash** — the same bytes embed as one `ImagePart` / one QuestPDF image (perf P5).
7. **Lists = flat bullets/numbers** in v3 (`AddBullet`/`AddNumber`); a full multi-level `numbering.xml`
   engine is a later slice.
8. **Mail-merge is the headline and the perf win** — `{{X}}` tokens are reconstituted **across runs** before
   replacement (the v1 pitfall), loops repeat a block, and one model renders to N outputs (optionally parallel).
9. **Per-section orientation/size = docx-only** (PDF stays document-global, as v2 documented).
10. **Watermark / PDF password are PDF-leaning**: watermark via `page.Background()` (PDF) + background image
    (docx); password via `SetOptions(o.Password)` (PDF-only, docx has no equivalent).
11. **Async is additive** — new `*Async` methods; the sync `Save/SaveAs/SavePdf` are unchanged.
12. Content-model types (`WordRun`, `WordImage`, `WordListItem`, …) are **internal**; the public surface is
    the builders + `WordDocument` members + the small `WordColor`/`WordAlignment` enums. Tests assert by
    **round-trip** (re-open the `.docx`), consistent with v1/v2.

## Performance

| # | Proposal | Why people ask | Feasible on our stack | Effort |
|---|----------|----------------|------------------------|--------|
| P1 | `SaveAsync` / `SaveAsAsync` / `SavePdfAsync` | v1 is sync; batch/report jobs block | wrap the existing stream write | S |
| P2 | **Build-once, render-many** (mail-merge) | the #1 "at scale" ask (Aspose batch; DocX templates) | reuse model + QuestPDF lazy content | H |
| P3 | **Batch** render N docs, optionally parallel | invoices/reports = hundreds of docs | QuestPDF is process/thread-safe | M |
| P4 | Large-table hardening + measure (10k+ rows); stream-friendly docx write | OOM/slow on big docs | keep model; ensure streaming `Save`; don't rewrite | M |
| P5 | **Image dedup / cache** by content hash | repeated logos waste memory/size | dedup in both serializers | S |
| P6 | Meaningful `IDisposable` + a **baseline benchmark** (CI, test-only dep) | `Dispose()` is a no-op; no perf signal | BenchmarkDotNet in Tests only | S |

Note: QuestPDF already gives **lazy, paginated content** — lean on it rather than pre-rendering; the
model stays the source of truth, but we avoid materializing the whole PDF tree up front and we
**reuse** a built document skeleton across mail-merge records.

## Slices (ship order)

- **v3.1 — Rich text + styles + metadata + alignment/spacing.** Smallest, highest leverage; unblocks
  *styled* reports. Core items 1–2.
- **v3.2 — Tables v2.** borders/shading/widths/repeat-header; **col-span** (rowspan deferred). Core item 3.
- **v3.3 — Media + links + lists.** images, hyperlinks, bullets/numbers. Core items 4–6.
- **v3.4 — Headline: mail-merge / template + async I/O + batch.** The biggest value and the biggest
  perf story. Headline items 7–9.
- **v3.5 — Stretch: TOC + watermark + PDF password + per-section orientation (docx).** Ship if the core
  lands clean.

Each slice: **additive, dual-serialize, no new dependency, v1/v2 API unchanged**, with a docx round-trip
test + a PDF smoke test + a dependency-rule check, exactly as v1/v2.

## Review focus (failure modes the spec implies; tests must pin them)

1. **Rich-run round-trip (DOCX)** — re-opened `.docx` has `w:rPr` with the right `w:color`/`w:b`; PDF shows
   colored/bold text.
2. **Metadata round-trip** — `core.xml` carries author/title; PDF metadata dict is set.
3. **Tables v2** — borders/shading/widths/repeat-header present in docx and rendered in PDF.
4. **Hyperlink** — `w:hyperlink` + external relationship; PDF `Link`.
5. **Image** — one `ImagePart` + `w:drawing` for the same bytes (dedup verified); PDF `Image` present.
6. **Lists** — `numbering.xml` + `w:numPr` in docx; bullet/number rendered in PDF.
7. **Mail-merge** — a `{{X}}` split across runs is replaced correctly; a loop repeats its block per record;
   N records → N valid outputs.
8. **Backward compatibility** — a v1/v2-style doc (no new features) still serializes to valid `.docx`/`.pdf`
   unchanged.
9. **Edge inputs** — null/empty text → empty run; a zero-width or empty table; empty image bytes → clear
   error, no crash.
10. **Dependency rule holds** after every slice.

## API notes (to be pinned via context7 for OpenXml `3.5.1` / QuestPDF `2026.9.2`)

- **OpenXml 3.5.1**: confirm exact property names for `w:rPr` color/bold/italic/size, `w:pPr`
  alignment/spacing, `styles.xml` + `w:pStyle`/`w:rStyle`, `w:tblBorders`/`w:shd`/`w:tblGrid`/`w:tcW`/
  `w:tblHeader`/`w:gridSpan`/`w:tcMerge`, `w:hyperlink` + external relationship, `ImagePart` +
  `w:drawing`/`w:blip`, and `numbering.xml` (abstractNum/num/levels + `w:numPr`). Build on the
  string-valued-property pattern v1/v2 established.
- **QuestPDF 2026.9.2**: confirm `Table` border/background/`ColumnWidth*` + repeated-header APIs,
  `Image.FromBytes`, `Link(url)`, `SetOptions(o => o.Metadata = …)` and `o.Password(…)` for the PDF
  metadata/password, `page.Background()` for the watermark, and that the current/total-page helpers
  (`CurrentPageNumber`/`TotalPages`) from v2 still hold.

## What's left to the builder

- Pin the exact OpenXml 3.5.1 / QuestPDF 2026.9.2 API names in the table above against the installed
  packages (do not hard-code property names from memory).
- Decide the `Merge`/template signature and loop/repetition model (per-record callback vs. a declared
  template with `{{X}}` blocks + `Repeat`).
- Decide `WordWidthUnit` (points vs. percentage vs. both) and the col-span API on `AddRow`.
- Test temp-file cleanup and page-count assertions that are robust to pagination (as in v1/v2).
- Samples + README updates mirroring each slice, with the deferred items (rowspan, RTL, charts,
  per-section PDF geometry) marked as documented limitations.
- A baseline benchmark (P6) recorded so later slices can guard against regressions.
