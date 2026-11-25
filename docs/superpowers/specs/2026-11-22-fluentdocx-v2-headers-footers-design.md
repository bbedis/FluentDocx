# FluentDocx v2 — Slice 1: Sections, Headers/Footers, PAGE/NUMPAGES fields

Date : 2026-11-22
Statut : en attente d'approbation (suite de v1, `2026-11-20-fluentdocx-design.md`)

> This is the first v2 slice of the roadmap in the v1 design doc ("Phases suivantes",
> phase 1). v1 is complete and green (build clean on net8/9/10, 36/36 tests, dependency
> rule holds). This slice adds sections + headers/footers + the `PAGE`/`NUMPAGES` fields
> on top of the existing model, without changing the v1 public API.

## Intent & why

Reports, letters and invoices need a repeating header/footer and a "Page X / Y" footer.
v1 can only produce body content. This slice gives the model a **document-global header
and footer** that may contain text and **page-number fields**, plus a **section break**
that starts a new section on a new page. The goal is a clean, dual-serializable slice:
the *same* model must render in both `.docx` (Open XML SDK) and `.pdf` (QuestPDF) without
either serializer's types leaking to the caller.

## Goals

- Document-global **header** and **footer**, each a fluent sequence of text spans and
  page-number fields, with a single alignment.
- **`PAGE`** and **`NUMPAGES`** as first-class field elements, rendered by *both*
  serializers (DOCX field code; QuestPDF current/total-page placeholder).
- **`AddSection()`** — start a new section on a new page.
- Both serializers render the full slice. No new dependency. v1 API unchanged.

## Non-goals / deferred (documented limitations)

- **Per-section *distinct* headers/footers or page geometry** — deferred. QuestPDF renders
  one global per-page header/footer and has no per-section geometry, so the model is
  document-global. A per-section model (DOCX-first) was considered and rejected for this
  slice (see Approaches). This is a known, documented gap on the PDF side; the header/footer
  applies document-wide.
- **Split alignment in one footer** (e.g. "Confidentiel" left + "Page 1/2" right on the same
  line) — deferred. v2-phase-1 supports one alignment per header/footer.
- **Header/footer text formatting** (bold/italic/size inside the header/footer) — deferred;
  header/footer content is plain text + fields.
- Other field kinds beyond `PAGE`/`NUMPAGES` — the field enum is extensible but only these
  two are implemented.

## Anti-goals (what would make this a failure even if it compiles)

- A `.docx` Word cannot open, or where the footer shows "0 / 0" until hand-edited in a way
  that looks broken. (Fields carry a sane cached value; Word refreshes them — that is normal.)
- A PDF whose footer text is escaped garbage or whose page count is wrong.
- A new `PackageReference` (the dependency rule must still hold: only OpenXml + QuestPDF).
- An API that leaks `DocumentFormat.OpenXml.*` or `QuestPDF.*` types to the caller.
- A change to the v1 public API or to `WordDocument.Elements` being a flat
  `IReadOnlyList<WordElement>` (stays additive).

## Constraints (unchanged from v1)

- TFMs: `net8.0;net9.0;net10.0`.
- Dependencies ONLY: `DocumentFormat.OpenXml` (MIT, pinned `3.5.1`) + `QuestPDF`
  (community license, pinned `2026.9.2`). No other `PackageReference`.
- Cross-platform, no P/Invoke, no COM, no system binary.
- Public surface = the in-memory model; no OpenXml/QuestPDF types leak.
- I/O synchronous.
- Verify the dependency rule after the change: `dotnet list package -r net8.0 --project
  FluentDocx` must show only the two deps.

## Architecture (unchanged principle)

The in-memory model remains the single source of truth. Two serializers consume it:

```
WordDocument (fluent entry point, returns `this`)
  ├── body elements : WordParagraph, WordTable, + WordSection (this slice)
  ├── document-global Header : WordPageContent   (text spans + PAGE/NUMPAGES fields)
  ├── document-global Footer : WordPageContent
  │
  ├── IDocxSerializer  →  DocumentFormat.OpenXml  →  .docx   (sectPr + HeaderPart/FooterPart + fields)
  └── IPdfExporter     →  QuestPDF               →  .pdf    (page.Header()/page.Footer() + page-number)
```

The model is **additive**: `WordSection` is a new element in the flat `Elements` list;
`Header`/`Footer` are new document-level members. No existing type changes shape.

## The dual-serialization crux (why document-global)

`PAGE`/`NUMPAGES` and headers/footers map onto fundamentally different primitives:

| Concern | Open XML SDK (`.docx`) | QuestPDF (`.pdf`) |
|---|---|---|
| Header | `HeaderPart` referenced from a `w:sectPr` via `w:headerReference` | `page.Header()` — one slot, repeated on every page |
| Footer | `FooterPart` referenced from a `w:sectPr` via `w:footerReference` | `page.Footer()` — one slot, repeated on every page |
| `PAGE` | field code (`w:fldSimple`/complex field, `instr="PAGE"`) | `t.CurrentPageNumber()` |
| `NUMPAGES` | field code (`instr="NUMPAGES"`) | `t.TotalPages()` |
| New section | `w:sectPr` with `w:type="nextPage"` | `PageBreak()` between content items |

QuestPDF is **global-per-page** with no per-section notion; Open XML is **section-based**.
Document-global is the only shape both can honor fully, which is why this slice is
document-global and per-section distinct geometry/headers are deferred.

## Model shape (proposed public API)

```csharp
// FluentDocx.Model — new in this slice
public enum WordFieldKind { Page, NumPages }                 // extensible later
public sealed class WordSection : WordElement { }             // "new section on a new page"
public sealed class WordPageContentBuilder                   // builder for a header or footer
{
    public WordPageContentBuilder AlignLeft();
    public WordPageContentBuilder AlignCenter();
    public WordPageContentBuilder AlignRight();
    public WordPageContentBuilder Text(string text);
    public WordPageContentBuilder PageNumber();              // PAGE
    public WordPageContentBuilder TotalPages();              // NUMPAGES
}

// WordDocument — additive members (v1 surface untouched)
public WordDocument Header(Action<WordPageContentBuilder> configure);
public WordDocument Footer(Action<WordPageContentBuilder> configure);
public WordDocument AddSection();                            // appends a WordSection element

// Internal content model (consumed by the serializers; asserted via round-trip, not exposed):
// WordPageContent { PageContentAlignment Alignment; IReadOnlyList<WordPageContentItem> Items; }
//   WordPageContentItem  ->  WordTextSpan { string Text }  |  WordField { WordFieldKind Kind }
//   PageContentAlignment { Left, Center, Right }
```

Usage:

```csharp
WordDocument.Create()
    .AddHeading("Rapport annuel", 1)
    .AddParagraph("Voici le rapport de l'année 2026.")
    .Header(h => h.AlignLeft().Text("Confidentiel"))
    .Footer(f => f.AlignRight().Text("Page ").PageNumber().Text(" / ").TotalPages())
    .AddSection()
    .AddParagraph("Deuxième section.")
    .Save("rapport.docx");
```

**Builder decisions (my calls, to validate):**
- `Header`/`Footer` **last call wins** (replaces any previous one) — a document-global
  header/footer is a single value. (Could instead throw on a second call; replacing is the
  friendlier, less surprising choice.)
- Alignment is **per header/footer** (one value), set by `Align*`; default **left** if unset.
- `Text(null)` → empty text span (mirrors v1's `text ?? string.Empty`).
- The content items are **internal**; the public surface is the builder + the three
  `WordDocument` methods + `WordSection` + `WordFieldKind`. Tests assert header/footer
  behavior by **round-trip** (re-open the `.docx`), consistent with v1's philosophy — the
  content model stays out of the public surface.
- `WordFieldKind` is public so it can grow (`Date`, `Time`, …) without a breaking change;
  only `Page`/`NumPages` are implemented.

## Dual-serialization details

### DOCX — `OpenXmlDocxSerializer`
- Build the body as today, inserting a section break at each `WordSection` element.
- **Section break**: emit a `w:sectPr` with `SectionStartValues.NextPage`. A section break
  in OOXML is the `w:sectPr` of the section that *ends* there; the body's final `w:sectPr`
  is the last section.
- **Header/footer parts**: create one `HeaderPart`/`FooterPart` per configured
  header/footer (`mainDocumentPart.AddHeaderPart()` / `AddFooterPart()`), populate each with
  a `Header`/`Footer` whose paragraphs are built from `WordPageContent` items (text →
  `w:r > w:t`; alignment via `w:jc w:val="left|center|right"`).
- **Field rendering** (`PAGE`/`NUMPAGES`): emit the canonical complex field — a run sequence
  of `FieldChar`(begin) / `InstrText` / `FieldChar`(separate) / `Text`(cached value) /
  `FieldChar`(end) — the form Word itself produces and the easiest to assert on round-trip
  (look for `InstrText` = `PAGE`/`NUMPAGES`). `FieldSimple` is a noted alternative; not used
  in this slice.
- **Reference the parts on every `w:sectPr`** (each intermediate section break's `w:sectPr`
  plus the body's final `w:sectPr`) so the header/footer appears on every page/section. All
  references point at the same part via the same relationship id.
- A doc with no header/footer is unchanged from v1 (no parts, no `w:headerReference`).

### PDF — `QuestPdfExporter`
- Restructure the page from the current single `page.Content().Column(...)` to
  `page.Header()` / `page.Content()` / `page.Footer()` (all global, one each).
- `page.Header()`/`page.Footer()` render the document's header/footer content: a text span →
  `t.Span(text)`; a field → `t.CurrentPageNumber()` / `t.TotalPages()` (both extension
  methods on the `TextDescriptor`, confirmed via context7 for 2026.9.2). Alignment via
  QuestPDF `.AlignLeft/Center/Right()`.
- **Fields** (confirmed): `PageNumber()` → `CurrentPageNumber()`; `TotalPages()` →
  `TotalPages()` (the two-pass `DocumentLength`), inside the footer/header's
  `Text(t => { ... })`.
- `WordSection` → `PageBreak()` between content items — QuestPDF 2026.9.2's page-break
  extension (the modern name for the old `NewPage()`), so `AddSection()` starts a new page.
- Per-section geometry is not modeled (document-global), so there is no per-page geometry to
  reconcile — one `Page` layout for the whole document.
- QuestPDF still requires the license tier be set (Community default, as in v1).

## Review focus (failure modes the spec implies; tests must pin them)

1. **Field round-trip (DOCX)** — a footer with `PageNumber()`/`TotalPages()` re-opened as a
   `.docx` yields field codes whose instruction is `PAGE`/`NUMPAGES` in the footer part.
   → both serializers' field path.
2. **Header/footer parts present (DOCX)** — a doc with a header and a footer re-opened has a
   `HeaderPart` and a `FooterPart` containing the configured text.
3. **Section break (DOCX)** — `AddSection()` re-opened yields ≥ 2 `w:sectPr`, and the
   intermediate one is `nextPage`.
4. **Alignment (DOCX)** — a `AlignRight()` footer paragraph carries `w:jc w:val="right"`.
5. **PDF smoke with header/footer/fields** — export with a footer `Page X / Y` and one
   `AddSection()` yields a non-empty `%PDF` with page count ≥ 2 (the section forces a page).
6. **Backward compatibility** — a v1-style doc with no header/footer/section still
   serializes to valid `.docx` and `.pdf` unchanged.
7. **Edge inputs** — null text in a header/footer span → empty run (no crash); a footer of a
   lone `PageNumber()` (no surrounding text) → valid field.

## API notes (confirmed via context7, 2026-11-22)

- **QuestPDF 2026.9.2**: a new page is `PageBreak()` on the content container (the modern
  name for the old `NewPage()`); page-number fields are `t.CurrentPageNumber()` and
  `t.TotalPages()` (extension methods on the `TextDescriptor`), used inside the
  footer/header's `Text(t => { ... })`.
- **Open XML SDK 3.5.1** (building on the string-valued-property pattern v1 established):
  create the parts with `mainDocumentPart.AddHeaderPart()` / `AddFooterPart()`, reference
  each from every `SectionProperties` via `HeaderReference`/`FooterReference`
  (`HeaderFooterTypeValues.Default`), emit a section break via `SectionStartValues.NextPage`,
  and render a field as a run sequence of
  `FieldChar`(begin) / `InstrText`(" PAGE " / " NUMPAGES ") / `FieldChar`(separate) /
  `Text`(cached value) / `FieldChar`(end) — the canonical Word form and the easiest to assert
  on round-trip. `FieldSimple` is a noted alternative.

## What's left to the builder

- Pin the exact OpenXml 3.5.1 property names for the complex-field run sequence above against
  the installed package (the `FieldChar` begin/separate/end values and `InstrText` shape).
- Test temp-file cleanup and a page-count assertion that is robust to pagination.
- A sample and README update mirroring the usage above, marking per-section geometry/headers
  and split alignment as deferred.
