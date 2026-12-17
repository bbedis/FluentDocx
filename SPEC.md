# FluentDocx — Specification

**Spec-Driven Development.** This file is the requirements spec: what the library MUST do,
observable as behavior, with the acceptance criteria each requirement answers to and the test
classes that verify it. Work follows the order **spec → plan → code**: a feature starts as a
requirement here (or an amendment to one), gets a plan under `docs/superpowers/plans/`, then
code and tests, and the spec is amended in the same change that lands it.

Companion documents, each with a different job:

| Document | Job |
|---|---|
| `SPEC.md` (this file) | Requirements and acceptance criteria — the contract |
| `README.md` | Usage: how to call the API |
| `docs/features.md` | Verified feature inventory and assembly history |
| `CLAUDE.md` | Current state, hard constraints, measurement record |
| `docs/superpowers/plans/` | Design plans — the slice records |

Requirements are numbered `FR-nn`. A requirement is **satisfied** when every acceptance
criterion passes; a criterion that cannot be met is a defect, not a documentation note.
Recorded limitations (§7) are deviations the spec states openly — they are not satisfied
criteria.

---

## 1. Vision and scope

FluentDocx is a `.docx` engineering library for .NET 10: create, load, manipulate, sign and
convert Word documents, and export PDF, with **no Microsoft Office dependency, no paid NuGet
package, and no install-time system binary**. PDF export and PDF import are features of the
`.docx` product, not separate products.

The library is **not** a Word-equivalent page-layout engine and **not** an Aspose.Words
equivalent; the fidelity boundary is stated in §7 rather than hidden.

## 2. Hard constraints

These are not requirements with alternatives — they are the ground the library is built on.

- **NFR-1 Independence.** No paid NuGet package. No external system binary (no
  LibreOffice/`soffice`, no Word/COM). "Zero binary" means no *install-time* binary;
  SkiaSharp's platform-native assets inside NuGet packages are the accepted exception.
- **NFR-2 Allowed dependencies.** Exactly the packages in the table below, each tied to the
  feature that requires it. **Nothing else may be added without amending `CLAUDE.md`'s table.**

  | Package | License | Version | Enables |
  |---|---|---|---|
  | `DocumentFormat.OpenXml` | MIT | 3.5.1 | `.docx` read/write |
  | `System.Security.Cryptography.Pkcs` | MIT (first-party) | 11.0.0 | CMS/PKCS#7 signatures |
  | `PdfPig` | Apache-2.0 | 0.1.16 (pinned, pre-1.0) | PDF → `.docx` import |
  | `SkiaSharp` | MIT | 4.159.0 | `.pdf` export + `.docx` → image |
  | `SkiaSharp.HarfBuzz` | MIT | 4.159.0 | shaping-aware measurement and draw |
  | `HarfBuzzSharp` | MIT | 15.0.0.100 | the shaping engine (transitive) |
  | `BenchmarkDotNet` | MIT | — | benchmarks — **test-only** |
  | `Bogus` | MIT | 35.6.5 | fake CV data — **test-only** |
  | `AngleSharp` | MIT | 1.11.1 | HTML → `.docx` import (FR-25) |
  | `Markdig` | MIT | 1.6.0 | Markdown → `.docx` import (FR-25) |

  Both markup rows are the amendment FR-25's plan requires, and each became real in the slice that
  landed its code; the version recorded is the one `dotnet restore` resolves, not the one nuget.org
  advertised when the plan was written. A package is never in this table ahead of its code.

- **NFR-3 Clean boundary.** No public API signature leaks Open XML SDK, PdfPig, SkiaSharp or
  SkiaSharp.HarfBuzz types. The in-memory document model is the public surface; converter
  input types stop at their seams (`IPdfImporter`, `IDocxSerializer`, `IPdfExporter`,
  `IDocxLoader`, `IDocxRedactor`).
- **NFR-4 Target.** .NET 10 only (net8/9 dropped 2026-12-08 — they produced nothing but Pkcs
  TFM warnings). Cross-platform: Windows / macOS / Linux.
- **NFR-5 Quality gate.** Line coverage ≥ 95%, measured with
  `dotnet test --collect:"XPlat Code Coverage"`, before any commit that touches code. Every
  public API method has at least one unit test exercising its direct path. All tests green.
- **NFR-6 Model is the source of truth.** Serializers consume the in-memory model; they do not
  define it. A paragraph is a sequence of runs (text + formatting), so template replacement
  works across runs fragmented into multiple `<w:r>` elements.
- **NFR-7 Stream-first I/O.** Operations accept and return `Stream`s where a stream is
  meaningful; path overloads exist for convenience.

## 3. Architecture requirements

- **FR-A1.** `WordDocument` is the fluent entry point; every mutator returns `this`
  (chainable). It owns no state beyond the model it accumulates into.
- **FR-A2.** Two serializers consume the model: `IDocxSerializer` → Open XML SDK → `.docx`;
  `IPdfExporter` → SkiaSharp → `.pdf`. Both render the same model; neither defines it.
- **FR-A3.** Element hierarchy: `WordDocument` → `List<WordElement>` of `WordParagraph`,
  `WordTable`, `WordImage`, `WordHyperlink`, `WordListItem`, `WordRule`, `WordField`,
  `WordBookmark`, `WordComment`, `WordContentControl`, `WordFootnote`, `WordEndnote`,
  `WordRevision`, `WordTableOfContents`, `WordSection`. Tables contain `WordRow`s; rows
  contain `WordCell`s. Headers/footers carry `WordPageContent`.
- **FR-A4.** Folders: `Model/` (elements + `DocumentModel`), `Serialization/` (writers,
  loader, redactors, `DocumentOutput` routing), `Template/` (`TokenReplacer`, `TemplateEngine`,
  `TemplateScope`, `BatchRenderer`), `Operations/` (document operations, converters,
  signatures), `Rendering/` (the internal Skia engine — `SKShaper` and friends stop here).

---

## 4. Functional requirements

### FR-01 Document creation, loading and saving

- `WordDocument.Create()`, `Create(path)`, both with an `EngineOptions` overload.
- `WordDocument.Load(path)`, `Load(stream)`, `LoadAsync(path)` — load an existing `.docx`
  into the model; all with an `EngineOptions` overload.
- `Load(path)` and `LoadAsync(path)` **route by extension**: `.docx` → the DOCX loader,
  `.html`/`.htm` → the HTML importer, `.md`/`.markdown` → the Markdown importer (FR-25); an
  unrecognised extension throws. `Load(stream)` has no extension to route on and stays `.docx`.
- `Save()`, `SaveAs(path)`, `SavePdf(path)` and `SaveAsync()`/`SaveAsAsync`/`SavePdfAsync`.
  Routing is by extension (`.docx` → serializer, `.pdf` → exporter); `SavePdf` forces PDF.

**Acceptance criteria**

1. `Create()` without a path followed by `Save()` throws — there is no silent fallback; an
   unrecognized extension throws too. *(DocumentOutputTests, WordDocumentTests)*
2. A loaded document round-trips: load → save produces a file whose model reloads equal —
   **the round trip is lossless**; dropping styles, settings or properties is a defect, not
   a limitation. *(PersistenceTests, LoaderFidelityTests, PackagePreservationTests)*
3. Async variants complete with the same result as their sync counterparts and return
   `Task`. *(WordDocumentAsyncTests, MergeAsyncCoverageTests)*
4. `Load("report.html")` and `Load("notes.md")` import instead of failing oddly; an
   unrecognised extension still throws; `Load(stream)` remains `.docx`-only. *(ImportRoutingTests)*

### FR-02 Paragraphs and runs

- `AddParagraph(text)`, `AddParagraph(p => …)` (single-run paragraph with paragraph-level
  formatting), `AddParagraph(r => …)` (multi-run paragraph, per-span formatting via
  `WordRunBuilder`: `Bold()`, `Italic()`, `FontSize()`, `FontName()`, `Color()`, `Text()`…).
- Run formatting: bold, italic, size, font name, color, underline (+ underline *styles*:
  `WordUnderline` incl. Wave), strike, double strike, superscript, subscript, highlight
  (`WordHighlight`), character spacing, and the fourteen decorations — `AllCaps`,
  `SmallCaps`, `Emboss`, `Imprint`, `Hidden`, `WebHidden`, `NoProof`, `Outline`, `Shadow`,
  `RightToLeft`, `ComplexScript`, `SpecVanish`, `SnapToGrid`, plus the complex-script weights
  `BoldComplexScript`/`ItalicComplexScript` (`w:bCs`/`w:iCs`).
- The paragraph mark carries its own run-property block: mark bold, mark color, mark
  underline, mark complex-script weights — all read at load and written back.
- Paragraph-level: alignment, spacing before/after, right indent, page-break-before.

**Acceptance criteria**

1. Every stated run property survives a save → load → save cycle with its value intact,
   including `w:bCs`/`w:iCs` and the paragraph-mark properties. *(RunDecorationTests,
   RunFormattingTailTests, RichTextSerializerTests, OpenXmlDocxLoaderTests)*
2. Run properties are emitted in `CT_RPr` schema order — the single builder
   `RunPropertyMapper.AppendRunFormatting` is the only place they are constructed, and
   schema-validation tests fail if the order regresses. *(SchemaValidationTests)*
3. A paragraph given both a heading level and a named style carries exactly one `w:pStyle`
   (the named style stands in for the heading's). *(SchemaValidationTests)*

### FR-03 Headings

- `AddHeading(text, level)` — levels 1–9, default 1; each level maps to its built-in heading
  style.

**Acceptance criteria**

1. Levels 1–9 serialize to the corresponding heading styles and reload at the same level.
   *(WordDocumentTests, SchemaValidationTests)*

### FR-04 Paragraph layout

- Tab stops: `p.TabStops.Add(new WordTabStop(positionPt, alignment, leader))` — a literal
  `'\t'` in run text advances to the next stop; the leader fills the gap.
- Line spacing: `p.LineSpacing` + `p.LineSpacingRule` (`WordLineSpacingRule.Multiple` — a
  multiple of single spacing; `Exactly`/`AtLeast` — a height in points).
- Vertical text alignment per paragraph (`WordVerticalTextAlignment.Superscript`/…); the run
  builder's `Superscript()`/`Subscript()` say the same per run.

**Acceptance criteria**

1. Tab stops, line-spacing rules and vertical alignment round-trip through the loader and are
   honoured by the PDF renderer. *(TabStopTests, ParagraphLayoutTests,
   ParagraphFormattingTailTests)*

### FR-05 Tables

- `AddTable(t => …)`: `AddRow(params string[])` (ragged rows normalized to the widest row),
  `AddRow(row => …)` with per-cell configuration; `ColumnWidths(...)`,
  `Borders(style)` / `Borders(side, style)`, `RepeatHeader()`, `StyleName`,
  `Alignment`, `Autofit`, `CellMargins`, row height, cell width, col span (`ColSpan`),
  vertical merge (`RowSpan`), per-side cell borders, cell shading.

**Acceptance criteria**

1. A side the caller did not name is emitted as `w:val="nil"` — an omitted side would
   inherit from the table style instead. *(CellBorderTests, TablesV2Tests)*
2. Borders, shading, spans, repeat header, margins, alignment, autofit and per-cell width
   round-trip; cells keep run formatting inside a recovered or loaded table.
   *(TableGeometryTests, TableLayoutTests, TableFormattingTailTests, NestedCellTests,
   PdfTableTests)*
3. A table's indent travels with the document. *(LoaderFidelityTests)*

### FR-06 Lists

- `AddBullet(text)`, `AddNumber(text)`, `AddBullet(item => …)`; `WordListItem` carries
  `IndentLevel`, `LeftIndent`, `HangingIndent`, `StyleName` and numbered-vs-bulleted kind.
- The serializer writes `w:ilvl` from `IndentLevel` and a numbering part whose per-level
  geometry states the bullet glyph (Symbol `•`, Courier New `o`, Wingdings square) and the
  per-level indent; the loader reads `ilvl` back.

**Acceptance criteria**

1. A list item's level, indents and style reference survive the round trip.
   *(ImageHyperlinkListTests, ListItemStyleTests)*
2. Consecutive items of one kind form one list; the synthesised `ListParagraph` appears only
   for a document built here — a document whose items state their own style keeps it.
   *(ListItemStyleTests)*

### FR-07 Headers and footers

- `Header(h => …)` / `Footer(f => …)`: `AlignLeft()`/`AlignCenter()`/`AlignRight()`,
  `Text(...)`, `PageNumber()` (PAGE), `TotalPages()` (NUMPAGES). Document-global by default;
  per-section chrome round-trips through `Load` — a loaded `WordSection` carries its own
  header/footer content, honoured by serializer and PDF renderer.

**Acceptance criteria**

1. PAGE/NUMPAGES fields serialize as field runs and resolve in the PDF (page number and
   total). *(WordDocumentTests, SkiaPdfExporterTests)*
2. A section's chrome survives a round trip and renders per section. *(SectionSetupTests)*

### FR-08 Sections and page setup

- `AddSection()` — new section on a fresh page.
- `AddSection(p => …)` — states the setup of the section the break *ends*.
- `PageSetup(p => …)` — the document-global setup; `PageSetup(index, p => …)` — one section
  of a document that already exists, zero-based, a loaded document included; the last index
  (`n` for `n` breaks) is the document-global statement.
- The setup surface: `Landscape()` / `Portrait()`, `PageSize(widthPt, heightPt)`,
  `Margins(top, bottom, left, right)`, `HeaderDistance(pt)` / `FooterDistance(pt)` — all in
  points.

**Acceptance criteria**

1. A side not stated is not written — one section can differ without the rest moving.
   *(PageSetupTests, SectionSetupTests)*
2. An orientation stated turns a page size that contradicts it, in both engines;
   `Landscape()`/`Portrait()` on a loaded document route through `PageSetup` and turn a
   stated size. *(PageGeometryTests, WatermarkOrientationTests)*
3. The loader reads `w:pgSz/@w:orient` back — orientation survives a round trip as a
   statement, not only as a size. *(PageSetupTests)*
4. A section break is one element: a paragraph whose only content is a `w:sectPr` reads back
   as a `WordSection`, never as both a paragraph and a section. *(PageBreakRoundTripTests,
   LoaderFidelityTests)*

### FR-09 Images

- `AddImage(path)`, `AddImage(bytes, format)` with optional width/height. Formats: PNG,
  JPEG, GIF, BMP, WebP.

**Acceptance criteria**

1. An image serializes with its placement (size) and reloads; the PDF draws it at its
   bounding box. *(WordImageTests, ImageHyperlinkListTests, SkiaImageExporterTests)*

### FR-10 Hyperlinks

- Body-level: `AddHyperlink(text, url)` — round-trips through `Load`.
- Run-level: `r.Hyperlink(url)` — serializes as a `w:hyperlink` around the run, with the OPC
  hyperlink relationship type and a deterministic id.

**Acceptance criteria**

1. A body-level link and its text survive save → load → save; a run-level link serializes
   with the OPC relationship type. *(HyperlinkLoaderTests, ImageHyperlinkListTests)*

### FR-11 Rules and watermarks

- `AddRule()`, `AddRule(weight, color)`, `AddRule(r => …)` — a first-class element: a line,
  not a bordered table; `w:pBdr` in `.docx`, a drawn line in `.pdf`.
- `SetWatermark(text, color?, fontSize?)`, `ClearWatermark()`.

**Acceptance criteria**

1. A rule is the same thing in both outputs; a watermark survives the round trip and is
   drawn on every page. *(WordRuleTests, RuleSerializationTests,
   WatermarkOrientationTests)*

### FR-12 Extended elements

Joined through `AddElements([...])`; each carries its own OOXML part or run sequence.

- `WordField` — a 27-member `WordFieldKind`; emitted as a canonical
  begin/code/separate/result/end run sequence.
- `WordBookmark` — `bookmarkStart`/`bookmarkEnd` sharing an id.
- `WordFootnote` / `WordEndnote` — each with its own OOXML part.
- `WordComment` — text, author, initials.
- `WordContentControl` — a `w:sdt` with tag, optional alias and text; the *plain-text*
  control only (typed variants are additive when a consumer asks).
- `WordTableOfContents` — a `TOC` field with a configurable heading-level range.
- `WordRevision` — `w:ins`/`w:del` tracked changes.

**Acceptance criteria**

1. Each element serializes to its part/sequence and reloads as itself.
   *(FieldSerializationTests, WordFieldTests, BookmarkSerializationTests, NotesTests,
   CommentTests, ContentControlTests, TableOfContentsTests, TrackedChangesTests)*

### FR-13 Styles

- `Style(name, s => { … })` defines a named style; `p.StyleName = "name"` applies it to a
  paragraph.

**Acceptance criteria**

1. A named style survives the round trip; a paragraph carrying one emits exactly one
   `w:pStyle`. *(SchemaValidationTests, OpenXmlDocxSerializerTests)*

### FR-14 Document properties

- `Properties(p => …)` — the full OPC core-properties set: `Author`, `Title`, `Subject`,
  `Keywords`, `Created`, `Modified`, `Category`, `Comments` (the OPC description),
  `LastModifiedBy`, `Revision`, `Version`.

**Acceptance criteria**

1. Every field round-trips through `Load` → `Save` → `Load`. *(CorePropertiesTests)*

### FR-15 Template engine

- `Replace(key, value)` — scalar token replacement across fragmented runs.
- `ApplyTemplate(data)` — `{{Token}}`, `{{#each}}`, `{{#if}}` over a data object; binding is
  by public property name, case-insensitive, innermost scope first; blocks are
  paragraph-level (opener and closer each on a paragraph of their own; marker paragraphs
  consumed).
- `InspectTemplate()` — the tokens, loops and conditionals a template contains, before
  rendering.
- `Merge<T>(records, fill, outputPath, ext)` / `MergeAsync<T>` — batch generation, one file
  per record, numbered `0.docx`, `1.docx`, …

**Acceptance criteria**

1. A token split across runs is still replaced; an **unbound token stays visible** rather
   than vanishing. *(TokenReplacerTests, WordDocumentReplaceTests,
   WordParagraphReplaceTextTests)*
2. A block whose opener and closer share one paragraph is left as written rather than
   half-expanded. *(TemplateEngineTests)*
3. `InspectTemplate` reports exactly the tokens, loops and conditionals present.
   *(TemplateSchemaTests)*
4. Batch merge produces one file per record with the fill applied. *(MergeAsyncCoverageTests,
   TemplateEngineTests)*

### FR-16 Document operations

- `Merge(paths...)` / `MergeAsync(paths...)` — load each, append in order; `Append(other)`.
- `SplitBySection()` — one document per section break; content only, no styles or page
  content.
- `CompareWith(other)` — a positional report: `IsIdentical`, `Added`, `Removed`, `Changed`.
- `AcceptTrackedChanges()` / `RejectTrackedChanges()` — resolve every `w:ins`/`w:del`.
- `Redact(selector)` — removes text matching a predicate; strategies via
  `EngineOptions.Redactor` (`ExactMatchRedactor` default, `RegexRedactor` available).

**Acceptance criteria**

1. Split yields one document per section with the section's content; compare reports
   additions, removals and changes positionally; accept/reject resolve all revisions;
   redaction removes exactly the matching text. *(DocumentSplitterTests,
   DocumentCompareTests, TrackedChangesTests, RegexRedactorTests)*

### FR-17 Deterministic serialisation

Saving the same document twice produces **byte-identical files** — relationship ids, zip
entry order, timestamps and the core-properties part are canonical; two saves are equal by
SHA-256 in one process or across two. This is the prerequisite for signatures (FR-18).

**Acceptance criteria**

1. The determinism test fails if any churn source returns. *(DeterminismTests)*

### FR-18 Round-trip fidelity (the fidelity plan)

The `.docx` round trip must be **lossless**. Verified preservation, in the order the defects
were found:

1. Package parts preserved verbatim — including the numbering part. *(PackagePreservationTests)*
2. Numbering, run `szCs`/`lang`, paragraph and list-mark properties, per-cell margins, table
   indent, default tab stops (`WordSection.TabStopDistancePt` — section over document over
   Word's half inch, invariantly). *(LoaderFidelityTests, Phase2CoverageTests)*
3. A list's style reference (`WordListItem.StyleName`) travels with its items whatever the
   numbering branch says. *(ListItemStyleTests)*
4. Whitespace: `ReadWordText` strips exactly `#x20`/`#x9`/`#xA`/`#xD` — a non-breaking space
   (U+00A0) is content, never whitespace. *(LoaderFidelityTests)*
5. The paragraph mark's `w:rPr` is a full run-property block, read whole. *(LoaderFidelityTests)*
6. `w:docGrid/@w:linePitch` — `WordSection.DocGridLinePitchPt` /
   `DocumentModel.DocGridLinePitchPt` in points, written section-over-document-over 18 pt
   (360 twips), read at load. *(DocGridTests)*
7. Page breaks: `w:br/@type="page"` recovers as `pageBreakBefore` — equivalent, recorded.
   *(PageBreakRoundTripTests)*

**Acceptance criteria**

1. A real document (the CV) round-trips with its element census, numbering, styles and
   formatting intact — the structural and character diffs against the source are the
   acceptance measurement. *(LoaderFidelityTests, PersistenceTests)*

### FR-19 Digital signatures

- `DocumentSignature.Sign`/`Verify` (bytes), `SignFile`/`VerifyFile` (paths) — detached
  CMS/PKCS#7 (SHA-256) over the package bytes, via `System.Security.Cryptography.Pkcs`.
- The signature lives beside the `.docx`, not inside it; embedded (XAdES-style) signatures
  are out of scope by decision.
- Verification checks that content and signature agree; whether the signer's certificate is
  *trusted* is the caller's decision.

**Acceptance criteria**

1. A signature made over one save verifies against any other save of the same logical
   document — in this process or another (FR-17 is the prerequisite). *(SignatureTests)*

### FR-20 Conversion — HTML, Markdown, images

- `ToHtml()` — a standalone HTML5 document; `ToMarkdown()` — CommonMark/GFM. Both walk the
  model, so they work on a built and on a loaded document alike. Mapping is semantic where
  the target format allows it (headings, emphasis, pipe tables, lists, links, images as data
  URIs); elements with no equivalent render as inline markers; what the format cannot state
  (alignment, colour, page breaks in Markdown; the watermark in HTML) is dropped by
  statement, documented on the methods.
- `ToImages()` — one PNG per page, the PDF engine's own pages rasterised (composition shared
  with the exporter via `SkiaPdfExporter.Compose`, so a page and its PDF cannot disagree);
  one pixel per point (an A4 page is 595×842); watermark, headers, footers and page
  numbering drawn as on the page; mixed orientations give images of the different sizes.

**Acceptance criteria**

1. Conversion output is deterministic per model state; no new dependency is introduced.
   *(ConversionTests, SkiaImageExporterTests, SkiaPreviewTests)*

### FR-21 PDF import (§G.1)

- `WordDocument.LoadPdf(path)`, `LoadPdf(stream)`, `LoadPdfAsync(path)` — public
  `IPdfImporter` seam, internal `PdfPigImporter` (PdfPig) behind it; the engine is
  substitutable via `EngineOptions.PdfImporter` without the call site changing.
- PDF → DOCX is a **reconstruction**, not a round-trip. The reconstruction rules, each
  measured against a real document:

  1. Lines group by baseline; a same-size line runs on unless the page's evidence says
     otherwise.
  2. **Paragraph boundaries**: a size change ends a paragraph; a gap over 1.5× the page's
     modal pitch ends one and emits the blank paragraphs the gap counts (a gap of *k* pitches
     is *k−1* blanks); a line whose first word does not fit the previous line's column is a
     wrap, a line whose first word would have fit ended the previous paragraph
     (`ColumnEdgeOf`, `WrappedOnto`, `EndOf`, `FirstWordWidth`, `SpaceFraction`).
     `shortcut:` the right edge assumes equal side margins.
  3. **Pages**: a PDF page is a page — every page after the first ends the group with a
     section break; a page-size change ends the section before it with a break; page size
     and orientation carry per page.
  4. **Margins** default; **spacing** — the importer states `DocumentDefaults(0, 0, …)`, the
     one thing the page evidences; the line pitch and face stay unstated on purpose (a pitch
     this engine drew is this engine's convention, not the source's).
  5. **Fonts**: the PostScript resource name is stripped of foundry suffix and emphasis
     (foundry first — it glues to the emphasis), then mapped through the per-family table
     (`TrebuchetMS` → "Trebuchet MS", `CourierNew` → "Courier New", `TimesNewRoman` →
     "Times New Roman"); `MS` is not stripped by rule. A blank paragraph carries the page's
     dominant face and size as its mark.
  6. **Bold/italic** read from font details; underline is not (a path op, not a flag);
     images recover at placement; 90°/270°-rotated text recovers as text (the rotation itself
     is not representable); upside-down and diagonal text stays skipped, recorded.
  7. **Hyperlinks** recover from link annotations onto their runs; **headings** from a
     size-above-body heuristic.
  8. **Lists**: bullet/number glyphs are detected; a marker's **level is its X rank** among
     the page's marker positions (clustered, 1 pt tolerance); `LeftIndent = delta + 18 pt`,
     `HangingIndent = 18 pt` (Word's quarter-inch gap). The letter `o` (Word's second-level
     marker) is a marker only when the line is indented past the body edge **and** the
     following character is not a lowercase letter — both guards exist because wrapped prose
     (`octobre 2025`, `opérations logistiques.`) became phantom bullets.
  9. **Tables** recover through rule detection — a thin long rectangle in `Page.Paths` is a
     rule; a borderless table carries no evidence and stays plain text, recorded.

**Acceptance criteria**

1. Every rule above has a test on a handcrafted PDF whose geometry states the case
   (PdfToDocxTests); the seam is exercised without a PdfPig type in any public signature
   (PublicBoundaryTests, LoaderInterfaceTests).
2. A real imported document composes the same page count as its source PDF and its written
   numbering census matches the source's. *(measured on the CV artifacts; PdfToDocxTests)*

### FR-22 Fonts (§G.4)

- The package ships **Inter** — Regular / Bold / Italic / BoldItalic — as embedded resources
  with its SIL OFL 1.1 text and copyright notice beside them. Microsoft's own faces are not
  redistributable and are never bundled.
- A bundled family resolves **ahead of** the system's families (SkiaSharp 4.159 exposes no
  font-registration API, so `BundledFonts` is consulted before `SKFontManager.Default.MatchFamily`),
  so a document naming it renders the same everywhere.
- A family the package does not ship is substituted, and `SkiaPdfExporter.Substitutions`
  reports what a render had to swap — per instance, per export; a second export replaces
  what the first recorded. Reading it means owning the exporter (`EngineOptions.Pdf` is a
  factory).

**Acceptance criteria**

1. A document naming Inter renders without substitution; a document naming an uninstalled
   family records the substitution rather than raising. *(BundledFontsTests,
   SkiaFontResolverTests)*

### FR-23 Engine configuration

- `EngineOptions` record (`init`-only): `Docx`, `Pdf`, `DocxLoader`, `PdfImporter`,
  `Redactor` seams — configured **per document**, not process-globally; two documents in one
  process can use different strategies without interfering.
- `EngineOptions.Default` uses Open XML for `.docx`, the Skia engine for `.pdf`,
  `OpenXmlDocxLoader` for loading, `ExactMatchRedactor` for redaction. Strategies are fixed
  at construction and cannot change underneath a document.

**Acceptance criteria**

1. Two documents with different seams in one process do not interfere; a replaced seam is
   used by that document only. *(EngineOptionsTests)*

### FR-24 CvStudio — a separate product

`FluentDocx.CvStudio` is a genuinely separate product with its own domain model:
`CvTemplateEngine.RenderAsDocument` (4 overloads), `FluentCvBuilder`, `CvDataModel`,
`CvTheme` (seven built-ins — `Navy`, `Charcoal`, `SageTeal`, `CoralTerracotta`,
`ExecutiveBlue`, `Minimalist`, `ReferenceTemplate` — plus `CvThemes.Custom(...)`),
`CvLayoutPreset`, `CvSpacing`, `CvAvatarFit`, proficiency indicators (bar / dot / pill), and
layout blocks for summary, experience, education, skills, languages, projects,
certifications and avatar. Layouts: `SectionedTemplate` and `TimelineTemplate`, both taking
section labels from data (`CvSectionLabels`).

**Acceptance criteria**

1. Each template renders a complete CV from data; section headers appear once per section
   and a missing label never costs the caller their content. *(CvClassicTemplateTests,
   CvClassicTemplateWorkflowTests, CvFidelityTests, CvIntegrationTests,
   SectionedTemplateTests, TimelineTemplateTests)*

### FR-25 HTML and Markdown import — *built*

Plan: `docs/superpowers/plans/2026-12-17-fluentdocx-html-md-to-docx.md`. Six methods, no seam —
both parsers are `internal` and no parser type reaches a public signature (NFR-3), so these take no
`EngineOptions` parameter:

- `LoadHtml(path)`, `LoadHtml(stream)`, `FromHtml(html)` — **built**
- `LoadMarkdown(path)`, `LoadMarkdown(stream)`, `FromMarkdown(markdown)` — **built**

`Load*` takes a file or bytes; `From*` takes markup in hand — a path and a markup string are both
`string`, and telling them apart by sniffing content is the silent fallback FR-01 rules out. No
async variants: parsing is CPU work, and `LoadAsync(path)` routes (FR-01).

- **HTML** is parsed by a spec-compliant HTML5 parser: any markup is accepted, malformed markup
  recovers without throwing, and the mapping covers what the model can state — headings `h1`–`h9`,
  paragraphs, flow containers (`div`/`section`/`article`/`main`), `hr` → `WordRule`, `ul`/`ol`/`li`
  → list items with nesting as `IndentLevel`, `pre`/`code` → monospace, `table` with
  `colspan`/`rowspan` and a `thead` → repeat header, `a[href]` → hyperlink (run-level inside a
  block, a document element when it stands in the flow), `br` → `w:br`, `img` → `WordImage`,
  `title`/`meta` → document properties, and `style="page-break-before:always"` → a section break.
  Inline tags (`b`/`strong`, `i`/`em`, `u`/`ins`, `s`/`del`, `code`/`kbd`, `sup`/`sub`, `mark`,
  `font[color]`, `span[style]`) compose into run formatting, and a block's own `style` reaches the
  runs it holds; the `style` attribute is read for six properties and nothing else — `text-align`,
  `font-weight`, `font-style`, `text-decoration`, `color`, `background-color`. `small` states no
  size: a relative size has no absolute meaning without the base it scales from, and the document
  states no base.
- **Markdown** is parsed to an AST and mapped to the same target: ATX headings, paragraphs,
  bullet/ordered lists with nesting, blockquotes, fenced and indented code, thematic breaks, pipe
  tables, links, images, emphasis (`DelimiterCount` 1/2/3+ → italic/bold/both, `~~` → strike), code
  spans, line breaks, autolinks and HTML entities.
- **Images** come from a `data:` URI or a scheme-less relative path resolved against the input
  file's folder. Absolute paths, `file:` URLs, a path normalising outside that folder, and every
  non-`data:` scheme are refused and recorded — an import performs **no network fetch** and cannot
  read the caller's disk by walking `..`. A stream or text input has no folder, so a relative `src`
  is recorded rather than resolved against the working directory.
- **Link schemes** `javascript:`, `vbscript:` and `data:` become their text with no anchor, the
  same allowlist the outbound converter applies, through one shared guard so the two directions
  cannot drift.
- **What is dropped is recorded**, once per kind, in `LoadIssues` — the loader's own idiom:
  script/style/nav/form/SVG/comments, CSS classes and layout. A blockquote's implied indent is not
  recorded and not stated: CSS's 40 px is a browser's number, not a document's.

**Acceptance criteria**

1. Every element and every formatting property above lands in the model and survives a
   save → load cycle. *(HtmlToDocxTests, MarkdownToDocxTests)*
2. `ToHtml()` → `FromHtml` → `ToHtml()` is **byte-identical** to the first output for a document
   stating everything `ToHtml` can state; `ToMarkdown()` → `FromMarkdown` → `ToMarkdown()`
   preserves the element census, Markdown having dropped alignment and colour by statement (FR-20).
   *(HtmlToDocxTests.ToHtml_ThenFromHtml_ThenToHtml_IsTheSameDocument — built, and measured
   byte-identical on a real 45 KB document)*
3. `Load`/`LoadAsync` route an `.html`/`.htm`/`.md`/`.markdown` path to the right importer; an
   unrecognised extension still throws. *(ImportRoutingTests)*
4. Importing untrusted markup reads nothing outside the input's folder and fetches nothing: a
   `data:` image embeds, a relative one resolves, an absolute or `..`-escaping one is refused and
   recorded, and a malformed document imports best-effort with its issues recorded rather than
   throwing. *(HtmlToDocxTests, MarkdownToDocxTests)*

**Measured, not assumed** (plan §7.7): the import's *rendered* layout drifts from the source
document's, and every cause is outbound — `HtmlConverter` states no paragraph spacing, no page
geometry, no table borders and no column widths, and it never nests a `<ul>` inside an `<li>`. The
fixed point of criterion 2 is about what `ToHtml` *can* state, and it closes exactly.

---

## 5. PDF export engine (the Skia path)

The `.pdf` is drawn by the same pagination engine that composes pages — same page geometry,
line breaks, table geometry, fonts. It supports paragraphs, headings, tables (borders,
shading, spans, merges, repeating headers), images, hyperlinks (flattened to styled text —
Skia exposes no PDF annotation API, recorded), lists (one indent per level in the PDF — the
DOCX carries the levels), headers/footers with PAGE/NUMPAGES resolved, watermarks, section
breaks, and the §D3/§D4 formatting surface (run decorations, underline styles, line-spacing
rules, tab stops, character spacing).

**Acceptance criteria**

1. The engine's layout is covered by its own tests (composition, pagination, geometry,
   text measurement, table layout) and a PDF smoke test per feature. *(SkiaPdfExporterTests,
   PageComposerTests, PageGeometryTests, BlockLayoutTests, TextLineLayoutTests,
   SkiaTextMeasurerTests, SkiaCanvasRendererTests, TableLayoutTests, SkiaPdfRoundTripTests)*

## 6. Out of scope

Absence here is a decision, not an oversight.

| Capability | Why |
|---|---|
| Word-grade page-layout fidelity | Requires a layout engine. Not a dependency problem — a different product |
| DOC / ODT / RTF / EPUB round-tripping | Each needs a format parser outside the permitted set |
| OLE objects, ActiveX, VBA projects | High-risk binary manipulation; nothing in the repo needs them |
| SmartArt | Not model-editable even in Aspose.Words |
| AI features (grammar, summarize, translate) | Cloud-based in every implementation; requires a provider API key |
| Absolute positioning, text boxes, vector shapes | Not a layout engine |
| Embedded (XAdES-style) signatures | Out of scope by decision (§E) |
| Legacy form fields (`w:ffData`) | Content controls are the ECMA-376 standard; a second deprecated path would double the DOM surface |
| CSS-driven layout on import (classes, stylesheets, the cascade, `float`/`flex`/`grid`) | A browser's job, not a document's. Six inline properties are read (FR-25); a document whose formatting lives in CSS classes imports as plain text — correct, and why dropped kinds are recorded rather than guessed |

## 7. Recorded limitations

Stated deviations — known, measured, and accepted until a decision says otherwise:

1. **PDF import** composes the CV at 13/13 pages but over-splits paragraphs 1.07× (24 extra
   of 329); the right margin stays unstated (a PDF does not evidence it — a line's end says
   nothing about the column's edge); a real Word bullet whose text starts lowercase and
   unbroken (`oimportation`) reads as prose.
2. **The Skia PDF path** renders every list level at one indent; hyperlinks flatten to
   styled text; footnotes render inline.
3. **Headers/footers** carry one alignment per block; content is plain text + PAGE/NUMPAGES
   only; sections are addressed by index, never held (`WordSection` is internal);
   first-page/even-page variants are absent.
4. **Tables**: ragged rows normalize to the widest row.
5. **Body-level `AddHyperlink`** uses the `xlink` relationship type, not the OPC hyperlink
   type (the run-level path uses the OPC type); the round trip is unaffected.
6. **`ToImages()`** is one pixel per point with no format/resolution parameter — a preview,
   not a print raster.
7. **One family is bundled** (Inter); CvStudio themes still name Garamond, Merriweather and
   Lato — re-pointing them is a visual decision, not a consequence of bundling.
8. **Font metrics**: Skia's line metrics differ from Word's in ways confirmed unbounded —
   the per-face line-metrics table (§23 of the Phase G plan) is deferred by decision.
9. **HTML/Markdown import (FR-25)** — a blockquote's implied indent is not stated, and Markdown
   records that it did (`markdown/quote:`); a nested table travels as the cell's own element on the
   way in but the **loader** flattens it into the cell's text on the way back, so the import writes
   one and the read does not reconstruct it; `<small>` states
   no size; raw HTML inside Markdown is skipped rather than mapped through the HTML importer; there
   is no YAML/TOML front matter → properties; code is monospaced with a family the package does not
   ship, so it substitutes (FR-22); a table imported from HTML states no borders and no column
   widths, so it looks like any other table built here rather than like the browser's default; and
   a nested list arrives flat, because `HtmlConverter` never nests one on the way out.

## 8. Verification map

Requirement → the test classes that verify it. A requirement with no row is not satisfied.

| Requirement | Test classes |
|---|---|
| FR-01 create/load/save | WordDocumentTests, WordDocumentIntegrationTests, V4IntegrationTests, PersistenceTests, WordDocumentAsyncTests, DocumentOutputTests |
| FR-02 paragraphs & runs | WordParagraphRunsTests, WordRunTests, WordRunBuilderTests, RunDecorationTests, RunFormattingTailTests, RichTextSerializerTests, SchemaValidationTests |
| FR-03 headings | WordDocumentTests, SchemaValidationTests |
| FR-04 paragraph layout | TabStopTests, ParagraphLayoutTests, ParagraphFormattingTests, ParagraphFormattingTailTests |
| FR-05 tables | WordTableTests, TablesV2Tests, TableGeometryTests, TableLayoutTests, TableFormattingTailTests, CellBorderTests, NestedCellTests, PdfTableTests |
| FR-06 lists | ImageHyperlinkListTests, ListItemStyleTests |
| FR-07 headers & footers | WordDocumentTests, SectionSetupTests, SkiaPdfExporterTests |
| FR-08 sections & page setup | PageSetupTests, SectionSetupTests, PageGeometryTests, WatermarkOrientationTests, PageBreakRoundTripTests |
| FR-09 images | WordImageTests, ImageHyperlinkListTests, SkiaImageExporterTests |
| FR-10 hyperlinks | HyperlinkLoaderTests, ImageHyperlinkListTests |
| FR-11 rules & watermarks | WordRuleTests, RuleSerializationTests, WatermarkOrientationTests |
| FR-12 extended elements | FieldSerializationTests, WordFieldTests, WordBookmarkTests, BookmarkSerializationTests, NotesTests, CommentTests, ContentControlTests, TableOfContentsTests, TrackedChangesTests |
| FR-13 styles | SchemaValidationTests, OpenXmlDocxSerializerTests |
| FR-14 properties | CorePropertiesTests |
| FR-15 templates | TokenReplacerTests, TemplateEngineTests, TemplateSchemaTests, WordDocumentReplaceTests, WordParagraphReplaceTextTests, MergeAsyncCoverageTests |
| FR-16 operations | DocumentSplitterTests, DocumentCompareTests, TrackedChangesTests, RegexRedactorTests |
| FR-17 determinism | DeterminismTests |
| FR-18 round-trip fidelity | PackagePreservationTests, LoaderFidelityTests, Phase2CoverageTests, ListItemStyleTests, DocGridTests, PageBreakRoundTripTests, OpenXmlDocxLoaderTests, OpenXmlDocxLoaderEdgeTests |
| FR-19 signatures | SignatureTests |
| FR-20 conversion | ConversionTests, SkiaImageExporterTests, SkiaPreviewTests |
| FR-21 PDF import | PdfToDocxTests, LoaderInterfaceTests, PublicBoundaryTests |
| FR-22 fonts | BundledFontsTests, SkiaFontResolverTests |
| FR-23 engine options | EngineOptionsTests |
| FR-24 CvStudio | CvClassicTemplateTests, CvClassicTemplateWorkflowTests, CvFidelityTests, CvIntegrationTests, SectionedTemplateTests, TimelineTemplateTests |
| FR-25 HTML & Markdown import | HtmlToDocxTests, MarkdownToDocxTests, ImportMappingTests, ImportRoutingTests |
| NFR-3 clean boundary | PublicBoundaryTests |
| PDF engine | SkiaPdfExporterTests, PageComposerTests, PageGeometryTests, BlockLayoutTests, TextLineLayoutTests, SkiaTextMeasurerTests, SkiaCanvasRendererTests, TableLayoutTests, SkiaPdfRoundTripTests, RunResolverTests, DriverRetargetTests |
| Loader & serializer | OpenXmlDocxLoaderTests, OpenXmlDocxLoaderEdgeTests, OpenXmlDocxSerializerTests, DefaultTemplateTests, LoaderInterfaceTests |
| Coverage & schema | SchemaValidationTests, CoverageTests, CoverageBoostTests |

## 9. Amending this spec

A change that alters behavior amends the requirement here **in the same commit** as the
code. A change that adds a feature adds: the requirement (§4), its acceptance criteria, a
row in the verification map (§8), and — if it deviates from ideal behavior — a line in §7.
Plans live under `docs/superpowers/plans/`; the spec is the contract, the plan is the route.