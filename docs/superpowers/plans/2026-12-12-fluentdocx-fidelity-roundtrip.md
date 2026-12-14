# FluentDocx — Fidelity round trip & rich model

**Date:** 2026-12-12 · **Branch:** `feature/g1-pdf-to-docx` · **Status:** Phase 1 + Phase 2 slices 1–2 + Phase 3 built (2026-12-13); Phase 2 rest planned.
**Open — deferred to last (decision 2026-12-13):** the layout still drifts from the original in
Word. Extensive attempts the morning of 2026-12-13 did not close it: the PDF export shows a small
difference at page 12, the DOCX round trip a much larger one. Kept as the **last** thing to do —
retry later, perhaps with a new idea. Phase 2 (rest) waits on that retry. Phase 3 landed anyway
(2026-12-13) — it is the authoring surface, not the drift.
**Supersedes nothing; extends v7.** The v7 §G.1 PDF→DOCX slice is complete; this plan fixes a
defect in the *DOCX* round trip that §G never covered.

---

## 1. The problem

`WordDocument.Load(path)` → `SaveAs(path)` **loses data**. A real-world `.docx` re-saved through
FluentDocx reflows in Word — "every page takes more text", the last page diverges. Proven by
diffing a user's CV (`BADIS_Bacem_CV_2025-2.docx`) against its round trip:

| layer | original | round trip | verdict |
|---|---|---|---|
| `word/styles.xml` | 29,936 B — 6 authored styles (`Paragraphedeliste`, `Listepuces`, `TableauNormal`, `Policepardfaut`, `Aucuneliste`, `Normal`) | 8,926 B — FluentDocx's built-in English set | **custom styles dropped** |
| `word/settings.xml` | present (`defaultTabStop=708`, `characterSpacingControl=doNotCompress`, `compat`, `hyphenationZone`) | **absent** | **dropped** |
| `docDefaults` | `kern=2`, `ligatures=standardContextual`, `lang=fr-FR` | `en-US`, no kern/ligatures | **dropped** |
| run props | `szCs=28 ×28`, `sz=22 ×346` | `szCs` gone, `sz=22 ×345` | **dropped** |
| style refs in body | `Paragraphedeliste ×1` | `ListParagraph ×105` | **re-styled** |
| `word/theme`, `word/fontTable`, `docProps/*`, `webSettings.xml` | present | rebuilt from `DefaultTemplate` / absent | **not preserved** |
| sectPr, explicit `w:spacing`, text (23912 chars), paragraphs (444), page breaks (2) | — | — | preserved ✓ |

The Skia PDF export *looks* correct because `SkiaPdfExporter` renders from the in-memory model with
its own font metrics (§23 residue) — it never re-reads the dropped package layers. Word re-resolves
them and drifts. Same model, two renderers; only Word depends on what we throw away.

## 2. Root cause (in the code)

- `OpenXmlDocxSerializer.Serialize` (`OpenXmlDocxSerializer.cs:27`) builds a **fresh** package:
  `WordprocessingDocument.Create` → `AddMainDocumentPart`, then re-creates every part from
  `DefaultTemplate` — `StyleDefinitionsPart` from `DefaultTemplate.StylesXmlWith` (line 105),
  `ThemePart` from `DefaultTemplate.ThemeXml` (117), `FontTablePart` from `FontTableXml` (122),
  `NumberingDefinitionsPart` from `BuildNumberingPart` (167). **No `settings.xml`, no preservation
  of the source's own parts.**
- `DefaultTemplate.LoadedDocDefaultsXml` (`DefaultTemplate.cs:392`) rebuilds `docDefaults` from the
  model's `DocumentDefaults` but **hardcodes** `w:lang="en-US"` and the theme fonts — the source's
  `lang`, `kern`, `ligatures`, `rFonts` are not in the model, so they cannot be written.
- `OpenXmlDocxLoader.Load` (`OpenXmlDocxLoader.cs:16`) parses the body into the model, reads
  *referenced* styles only (`RegisterReferencedStyles`, line 114) and spacing/size defaults
  (`ReadDocumentDefaults`, line 38). Everything else in the package is discarded.
- `DocumentModel` (`DocumentModel.cs:19`) is `internal` and carries document-level geometry +
  `DocumentDefaults` (spacing + font size only) + elements/styles. It has **no store for the
  source package's parts**, and no per-section geometry of its own (sections are `WordSection`,
  internal).

So the round trip is lossy by construction: the model is not rich enough to represent a real
Word package, and the serializer rebuilds a stripped one instead of keeping the source's.

## 3. Goal (the standard this must meet)

> Loading a `.docx` reads **everything** into the model and loses nothing. Saving writes it all
> back. The model is as rich as Word — at minimum the most common formatting — so the user can
> override anything: a section's orientation (page 3 portrait→landscape), the font/bold/underline
> of any line or word, without the rest of the document moving.

Two honesty notes that shape the design:

1. **"Type every OOXML element" is open-ended.** Word's schema is thousands of elements; a
   literally-complete typed model is not a promise anyone can keep (Aspose.Words is years of a
   large team). Chasing it is a trap.
2. **"Lose nothing" is achievable, and it is the real goal.** The mechanism is *preservation* for
   what the typed model does not represent, plus *enrichment* for the common surface. Untouched
   content comes back byte-faithful; edited content is written from the model.

## 4. Approach

The model stays the source of truth — but it must **carry everything the loader reads**, by two
complementary mechanisms:

- **Preservation (opaque carry).** Package parts and body fragments the typed model does not
  represent are kept as raw XML on the model and written back verbatim. This is the safety net:
  it makes the round trip lossless *even for things we never type*.
- **Enrichment (typed model).** The common Word formatting is typed into the model so it is both
  faithful **and** editable — the "as rich as Word" direction, prioritised by what real documents
  use most.

Hard constraint unchanged: **no Word/COM, no LibreOffice** — the library stays independent. Word is
never a dependency; it is only the oracle the *user* checks against.

## 5. Phases

### Phase 1 — package-part preservation  *(stops the CV's drift)* — **BUILT 2026-12-12**

- **Model:** preservation store — `DocumentModel.PreservePart(name, bytes)` /
  `TryGetPreservedPart(name, out bytes)`, keyed by part name. Present ⇔ the document was loaded
  from a package; content-only operations (merge / clone) do not carry them.
- **Loader:** `CapturePackageParts` buffers the source stream into a `MemoryStream` (so a
  forward-only caller works), reads the raw zip entries with `leaveOpen: true`, and preserves
  `word/styles.xml`, `word/settings.xml`, `word/theme/theme*.xml` (normalised to `word/theme.xml`),
  `word/fontTable.xml`, `word/webSettings.xml`.
- **Serializer:** for a loaded document, writes the preserved bytes back **verbatim** via
  `AddNewPart` + `ChangeIdOfPart` (deterministic rel ids) + `FeedData` — `FeedData` reproduces the
  part bytes byte-identically (proven by byte-compare tests).
  - **Merge rule (corrected from this plan's first draft):** the preserved definition wins
    **verbatim**. The draft said "the merged style wins" — that was wrong: `RegisterReferencedStyles`
    rebuilds `WordStyle`s **lossily** (alignment / bold / italic / size / font / colour only), so
    merged-wins would overwrite a full source definition with the lossy reconstruction and re-introduce
    the drift. Model-registered styles are written only for **created** documents.
  - A **created** document (no preserved parts) keeps today's `DefaultTemplate` behaviour exactly
    (regression-tested).
- **Deferred to Phase 2** (with reasons):
  - `word/numbering.xml` — numId resolution: body list refs are re-derived to numId=1, so preserving
    the source numbering without rewriting the refs would leave them unresolvable; the two must land
    together.
  - `docProps/app.xml` — package-level part mechanics.
  - `docProps/core.xml` — routed through the **model** instead: `Load` now reads the core properties
    into `model.Properties` (it used to drop them — `ExtractProperties` existed but `Load` never
    called it). The serializer writes them via `PackageProperties`, which the SDK persists as the
    OPC-PM part `package/services/metadata/core-properties/core.psmdcp`, **not** the legacy
    `docProps/core.xml`; fields the model does not carry (e.g. `lastPrinted`) are still lost.
- **Fixes:** `styles.xml` (every custom style **and** the source `docDefaults` with `lang`/`kern`),
  `settings.xml`, theme, font table, web settings — each byte-identical on round trip (proven on a
  real CV). Document properties are preserved through the model (into `psmdcp`).

### Phase 2 — rich body model  *(makes the body itself lossless)*

- **Numbering preservation** *(slice 1 — BUILT 2026-12-12, "pure round trip")* — `word/numbering.xml`
  is preserved verbatim when the document has one **and every list item carries the numId it loaded
  with** (`WordListItem.NumId`, internal, loaded + `ApplyTo`-cloned): the source part is written back
  as-is and each body paragraph keeps its own source numId/ilvl, so a CV's twelve lists no longer
  collapse into one abstractNum. A document the user adds a list to breaks the all-NumIds condition —
  the rebuilt numbering writes instead and item NumIds are ignored (the rebuilt part defines only
  numId 1/2; a stray source id would dangle). `ApplyNumberingProperties` now takes the resolved
  numId; the bullet/numbered → 1/2 mapping moved to the caller. Verified by
  `PackagePreservationTests`: verbatim part + per-item numId/ilvl, and the added-list fallback.
- **Run properties** *(slice 2 — BUILT 2026-12-13: `szCs` + `lang`)* — `WordRun.FontSizeCs` /
  `WordRun.Language` and `WordParagraph.MarkFontSizeCs` / `MarkLanguage` (paragraph mark
  `w:pPr/w:rPr`), read at load and written back in `CT_RPr` order (`w:szCs` after `w:sz`;
  `w:lang` after `w:cs`, before `w:specVanish`), cloned through `ApplyFormattingFrom` /
  `CloneWithFormatting` / `ApplyTo`. Measured against the CV: `szCs` ×28 (26 runs + 2 marks),
  `lang` ×104 (73 runs + 31 marks), all uniform (`szCs=28`, `lang=en-US`) — the two run-level
  statements the CV actually carries. `rFonts` needs no slice: the CV's are uniform across the
  four scripts and `BuildRunFonts` already re-emits all four from the one family name. `kern` /
  `ligatures` are ×0 in the body — they live in `docDefaults`, which Phase 1 preserves verbatim
  inside `styles.xml`. Character spacing was already in the model. Verified by
  `LoaderFidelityTests` (load + round trip, run and mark). **Deferred:** `w:lang`'s `eastAsia` /
  `bidi` attributes (the CV states neither); paragraph-level (non-mark) `szCs`/`lang`;
  style-level `szCs`/`lang` (styles.xml is preserved verbatim anyway).
- **Paragraph properties:** the full `w:pPr` (spacing, indentation, tabs, borders, shading,
  `keepNext`/`keepLines`, …).
- **Style references** *(slice 3 — BUILT 2026-12-13, the layout-drift retry's first slice)* — found by a
  structural diff of a real CV's round trip rather than by another guess. `WordListItem` carried no
  `StyleName`, so a list Word writes **through a style** came back with no `w:pStyle` at all: the
  numbering, the spacing and the indent that style stated went unapplied, and the document reflowed in
  Word although its `numbering.xml` came back verbatim. `WordListItem.StyleName` is public, read at
  load (`ExtractListParagraph`) and written back whatever the numbering branch says; the synthesised
  `ListParagraph` still appears only for a document built here, which is what the old comment was
  protecting — its premise ("its source paragraphs stated no style") was true of that document and
  false in general. `WordParagraph.StyleName` and `WordTable.StyleName` already travelled; this closed
  the list case. Verified by `ListItemStyleTests` (4): the read, the write, the no-style pure round
  trip writing nothing, and a user-added item still taking the synthesised name. Suite 1215 + 57
  green, line coverage 96.51%.
  - **The same diff cleared the run layer.** On the CV the plan's §1 table was written against, run
    formatting survives almost intact — 699→696 runs carrying `w:color`, 284→283 carrying `w:b`,
    700→697 carrying `w:rFonts`. The large counts an element census reports for `color` (1134→696) and
    `u` (94→63) are **paragraph-mark** `w:rPr`, not runs; reading them as run loss would have chased
    the wrong layer. What the run layer really lacks is `w:bCs` (×111) and `w:iCs` (×7) — complex-script
    bold and italic, unimplemented in both directions — and the mark's own colour/underline.
  - **The table layer turned out not to be the drift, and this plan said otherwise.** The element census
    reported `w:tblW` (×7) and cell `w:shd` (6 of 7) as lost; reading the *values* showed every one is a
    no-op on this CV — all seven `w:tblW` are `w:w="0" w:type="auto"` and six of the seven `w:shd` are
    `w:val="clear" w:color="auto" w:fill="auto"`, which states **no** fill. `w:tcBorders/*/w:space` is
    `0` on all four sides, the default. `w:tblLook` is inert too: the CV's tables reference no
    `w:tblStyle`, so there are no table-style parts for the look to select. Writing these back would
    have been work that changed nothing.
  - **A census counts occurrences; it cannot see a value.** That is the lesson the slice turned on. The
    same probe re-run over the *values* found the one real difference: `<w:cols w:space="708"/>` on the
    source's `w:sectPr` against a hardcoded `720` in the writer.
- **The section's tab stop** *(slice 4 — BUILT 2026-12-14)* — `w:cols/@w:space` is the distance between
  columns, which in a single-column section is the **default tab stop**: where every implicit tab in the
  section lands. The serializer wrote the constant `"720"` whatever the document stated, so on a document
  whose own stop is 708 every tab moved 12 twips — and a tabbed line inside its wrap threshold can cross
  it, reflowing the section and repaginating everything below it. `WordSection.TabStopDistancePt` and
  `DocumentModel.TabStopDistancePt` carry it in points, read at load from the section and the final
  `w:sectPr` alike, and the writer states the section's over the document's over Word's half inch. The
  twips are rounded and written **invariantly** — a culture that decimal-separates with a comma would
  otherwise emit a value the schema rejects. Verified by `TabStopTests` (3): the stated stop comes back
  untouched, an unstated one still writes 720, and a section's own outranks the document's. Suite
  1218 + 57 green, line coverage 96.51%.
  - **No authoring surface was added** — `PageSetup` does not state a tab stop. Nothing asked for one;
    the slice is a round-trip fix. Adding `p.TabStopDistance(pt)` is a one-line follow-on if it is wanted.
  - **`w:docGrid/@w:linePitch` is the same class of gap and was left alone.** It is hardcoded to 360 and
    the CV happens to state 360, so it is correct here by coincidence; it is inert outside a document
    grid. Recorded, not chased.
  - **What the value diff left that is real but is not layout:** `w:bCs` (×111) and `w:iCs` (×7),
    complex-script bold and italic, unimplemented in both directions; the paragraph mark's own `w:color`
    (×438) and `w:u` (×31), which colour the pilcrow and nothing else; and `w:br/@type="page"` (×2),
    which the loader recovers as `pageBreakBefore` on the paragraph after — a representation change, not
    a lost break, with the paragraph count preserved at 444.
  - **Not a loss:** `w:rsid*`, `w:proofErr`, `w:lastRenderedPageBreak` — Word's own editing cache and
    proofing marks, correctly absent from a document we wrote.
- **The text itself** *(slice 5 — BUILT 2026-12-14)* — **the structural diff was not enough; the next
  probe compared the round trip's *characters* against the source's, and found a real one.** Both
  sides held 444 paragraphs, but the source's 23,953 characters came back as 23,914. Eighteen of the
  missing were **non-breaking spaces** — `gRPC retenu` arrived as `gRPCretenu`,
  `« SMSAvenue »` as `«SMSAvenue»`, `Contexte technique :` as `Contexte technique:`
  eight times over. Words glued together on the page.

    The cause was one call. `ReadWordText` strips a `w:t`'s edge whitespace unless it carries
    `xml:space="preserve"`, and it stripped with `string.Trim()`, which takes every character
    `char.IsWhiteSpace` calls whitespace — **and U+00A0 is one.** XML's own whitespace is
    `#x20`, `#x9`, `#xA` and `#xD`; a non-breaking space has never been in that set, in any spec,
    under any reading of `xml:space`. The strip is now `Trim(XmlWhitespace)` over those four.
    Verified by `Load_NonBreakingSpaceAtRunEdge_IsKept`, beside the existing rule it corrects; the
    whole-CV measurement went from 18 differing paragraphs to 2, and from 39 lost characters to 22 —
    the 22 being the two page-break paragraphs, whose text is a break and not a character.

    - **The premise the strip was built on is still unverified.** It assumed Word removes edge
      whitespace a `w:t` does not mark preserved, so that writing it back would put a space on the
      page the source never showed. Nothing in the repo can confirm or refute that — it needs a Word
      rendering. The change is safe under either answer: keeping a non-breaking space is right under
      every reading, and plain spaces behave exactly as before.
    - **The other two differing paragraphs are the page breaks, and they are equivalent.** A paragraph
      whose only content is `w:br/@type="page"` and an empty paragraph carrying `pageBreakBefore`
      both put the pilcrow line at the top of the next page. Left as it is.
- **The paragraph mark and the complex-script pair** *(slice 6 — BUILT 2026-12-14)* — the mark's
  `w:rPr` is a full run-property block, and the loader read four properties out of it and dropped the
  rest. On this CV that was the weight (**×75**), the colour (**×435**) and the underline (**×31**) of
  the pilcrow, plus the complex-script weight (**×10**); at run level `w:bCs` (**×101**) and `w:iCs`
  (**×7**) were unread in both directions. All of it travels now.

    - **The writer stopped hand-rolling the block.** `ParagraphMarkRunProperties` *is* a `CT_RPr`, so
      both mark sites — the paragraph's and the list item's — now call `RunPropertyMapper.AppendRunFormatting`
      like every other run-property block does. The two hand-written lists that knew the schema's order
      for four properties are gone; a property joins the mark by joining the model, not by being
      remembered in two more places.
    - **Verified by re-measuring the CV, which is the only measurement that counts here:** the mark's
      property census came back **identical**, and the run-level one lost nothing. Suite 1223 + 57
      green, line coverage 96.66%.
    - **What is left, and why none of it is chased.** Two runs — one per page-break paragraph — carry a
      `w:rPr` and no text at all; the split at the break has nowhere to put an empty run's formatting,
      and there is nothing for it to format. `w:rsid*`, `w:proofErr` and `w:lastRenderedPageBreak` are
      Word's own editing cache. `w:tblW type="auto"`, six of seven cell `w:shd fill="auto"`,
      `w:tcBorders/*/w:space="0"` and `w:tblLook` are no-ops on this document. `w:br/@type="page"`
      reads back as `pageBreakBefore`, which is equivalent. `w:docGrid/@w:linePitch` is still
      hardcoded to 360 and matches by coincidence.
- **`docDefaults`:** extend `DocumentDefaults` to carry `lang`, `kern`, `ligatures`, `rFonts` so a
  created-or-loaded document states what the source stated.
- **Opaque body fragments:** any body element the typed model does not represent is preserved as
  raw XML and re-emitted — the body-level safety net.
- **Fixes:** the body-level losses in the table above (re-styled refs, `szCs`, dropped run/para
  props).

### Phase 3 — per-section geometry + `PageSetup` authoring API  *(editability)* — **BUILT 2026-12-13**

- **Model:** each section already carried its own geometry (v7 Phase G task 11); the one side it
  lacked was the orientation, so `WordSection.Orientation` (`w:pgSz/@w:orient`) joined it and
  clones through. The document-global statement keeps `DocumentModel.PageOrientation`.
- **Public API:** `PageSetup` — a fluent statement of the orientation, the page size, the four
  margins and the two chrome distances, all in points, reached two ways:
  `WordDocument.PageSetup(p => …)` states the document-global setup — the last section's, and the
  fallback every other section answers to — and `WordDocument.AddSection(p => …)` states the setup
  of the section the break **ends**, the way Word's own `w:sectPr` states the section above it. A
  side the setup does not state is not written, so one section can differ without the rest moving:
  the "page 3 vertical→horizontal" case is
  `AddSection(p => p.Portrait()).AddParagraph(…).AddSection(p => p.Portrait()).AddParagraph(…).PageSetup(p => p.Landscape())`.
  A section of a document that **already exists** — including one a document was loaded with — is
  stated by its index: `PageSetup(2, p => p.Landscape())`. Zero-based, the last index (the break
  count) being the document-global statement; the index walks the element list to the nth break, so
  `WordSection` stays internal and its internal chrome sides stay unexposed.
- **An orientation turns the size.** Stating a landscape orientation over a portrait `w:pgSz`
  writes a page that contradicts itself, which Word may redraw. So a stated orientation turns a
  stated size to match — in the document-global statement (`PageSetup.ApplyTo`) and at write time
  for a section that inherits its size from the document (`OpenXmlDocxSerializer`,
  `SkiaPdfExporter.ResolveRange`). An **unstated** orientation never turns anything: the model's
  defaults to portrait, and reading that default as a statement would turn every loaded landscape
  page.
- **The two gaps this slice first recorded closed the same day.** The loader reads
  `w:pgSz/@w:orient` into both orientation fields (`ReadOrientation` — the statement over the
  implication), so a round trip no longer returns the orientation only as the size it wrote; and
  `WordDocument.Landscape()` / `Portrait()` route through `PageSetup`, so they turn a size a
  loaded document states instead of stating an orientation the written size contradicts — on a
  loaded landscape page `Portrait()` used to do nothing at all.
- **Remainders (recorded, not papered over):**
  - The sections are still not **exposed**: `WordSection` is internal — its chrome sides are
    `WordPageContent`, internal too — so a section is reachable only by index, never as an object
    a caller can hold.
  - A page whose `w:orient` and its `w:pgSz` disagree is read by the attribute and handed back
    that way on a re-save — the source's own page, not a rewritten one. Turning it at write time
    would need the writer to tell a stated orientation from the model's default one, which it
    cannot: the default is portrait, and reading it as a statement would turn every loaded
    landscape page. The turn lives where the statement is known — at authoring time.
  - No per-side margin, no gutter, no `w:cols` / `w:docGrid`, no section type beyond `nextPage` —
    none of them asked for.
- **Fixes:** editability without loss — a section states only what differs.
- **Verified by** `PageSetupTests` (28 tests): both statements read back through a load and
  through the page the PDF engine begins; the turn in both directions and in both engines;
  `w:orient` read from the written XML; a **loaded** document's section re-stated by index with
  the pages around it unmoved; `Landscape()` / `Portrait()` turning a stated size and the loader
  reading the attribute back; unstated sides left alone; the validation. Suite 1194 + 57 green,
  line coverage 96.48%.

## 6. Verification

- **Structural (portable, in CI):** preserved parts byte-compared against the source; a
  load→save→load round trip diffed for zero drift; the existing suite stays green.
- **Rendering (the user's Word):** no Word/COM here (hard constraint), so the final eyeball is the
  user's — open the round trip, confirm pagination holds. Structural byte-fidelity of the preserved
  layers is the strong portable guarantee: identical input into Word ⇒ identical output.

## 7. Risks & mitigations

- **Style preservation, not a merge** (this plan's first draft said "the merged style wins") — that
  would overwrite a full source definition with the lossy `RegisterReferencedStyles` reconstruction
  and re-introduce the drift. The built rule: the preserved definition wins verbatim; model styles are
  written only for created documents. Covered by byte-compare round-trip tests.
- **Numbering: dangling refs are worse than a rebuild** — the pure round trip requires every item
  to carry its source numId; any item without one (user-added list) flips the whole document to the
  rebuilt numbering with NumIds ignored. The two branches are covered by tests
  (`PackagePreservationTests`).
- **Existing tests assume `DefaultTemplate`** styles on load — the preserved path is additive (loaded
  docs keep their source verbatim; created docs keep the template); the suite confirms it (1195 green
  after the change; 1196 after slice 1 — 1139 + 57).
- **`CanonicalPackage` determinism** (E.0, signature prerequisite) — preserved parts are fed
  through the same canonical repackager; ordering/timestamps unchanged.
- **Scope creep** — phases land independently; Phase 1 alone is shippable and stops the drift.

## 8. Constraints (unchanged)

No Word/COM/LibreOffice. No new NuGet without amending CLAUDE.md's allowed-deps table. Clean
boundary (no OpenXml/PdfPig/Skia types in a public signature). Coverage ≥ 95%, all tests green
before commit. The library stays an independent, MIT-licensed .NET assembly.