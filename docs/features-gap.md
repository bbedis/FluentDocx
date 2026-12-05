# FluentDocx vs. Aspose.Words for .NET — Feature Gap Analysis

**Date:** 2026-12-05
**Compared against:** `docs/superpowers/plans/2026-12-05-fluentdocx-v6-features.md` ("Full Implementation Plan to Reach Feature Parity with Aspose.Words for .NET")
**Aspose.Words version researched:** 26.11.0 (NuGet, published 2026-11-10)

> **Provenance.** The Aspose.Words column was retrieved live from `docs.aspose.com`, `reference.aspose.com`, `products.aspose.com`, `purchase.aspose.com` and `nuget.org` on 2026-12-05. `WebSearch` was unavailable for the whole session, so this is fetch-driven, not search-driven. Items the research could not verify are marked **[unverified]** rather than asserted. The v6 column was read from the plan file and cross-checked against the repo.

---

## 1. Headline findings

### 1.1 Aspose.Words' value is its layout engine, not its object model

Aspose.Words ships its own page-layout engine which "mimics the way Microsoft Word's page layout engine works", producing output that looks "almost exactly as if it was done by Microsoft Word". NuGet 26.11.0 pulls **`SkiaSharp` (≥ 4.152.1)** to do this, alongside `Microsoft.Extensions.DependencyInjection` and `System.Text.Encoding.CodePages`.

FluentDocx uses **QuestPDF** — a different layout engine with different fidelity characteristics.

**Consequence:** DOM-level feature parity is reachable. **Output parity is not**, and the v6 plan never addresses this. This is the single most important gap and it is invisible in the plan, which treats "parity" as a list of types to add.

### 1.2 The v6 plan is mostly padding

The plan is ~1782 lines, but the real commitment is much smaller:

- The same file list repeated verbatim (`FluentDocx.Abstractions` lists 12 identical `DocValidation*Collection.cs` entries; `FluentDocx.Internal` lists all 26 helpers twice; `FluentDocx.Events` lists all 30 types twice).
- **Phase 5 re-lists Phase 1's types wholesale** — Tasks 5.2–5.6 duplicate 3.3, 1.9, 1.8, 1.7 and 1.6 respectively.
- Task 6.2 ends at `PlanetsBenchmark.cs` / `GalaxiesBenchmark.cs`; ~150 of its files are filler.
- **No code snippets, no test assertions, and no acceptance criteria anywhere.** Every task except the notes is a bare file tree.

The "≈78,000 LOC / 22–31 weeks" estimate is inflated by that filler.

### 1.3 The plan defines zero scope exclusions

Grep for `out of scope|deferred|non-goal|won't|unsupported|limitation|excluded|future|v7` returns one line — `DocUnsupportedException.cs`, an exception *type*, not a scope statement.

**Consequence:** every Aspose capability not listed in the plan is *unaddressed*, not deliberately deferred. The mail-merge and format gaps in §2 are silent rather than chosen.

---

## 2. Gap table

| Capability | Aspose.Words 26.11 | FluentDocx / v6 plan | Verdict |
|---|---|---|---|
| **Formats read/write** | 22 load+save: DOC, DOT, DOCX, DOCM, DOTX, DOTM, FlatOpc, RTF, WordML, HTML, MHTML, MOBI, AZW3, ODT, OTT, TXT, MD, PDF, EPUB. +5 load-only, +19 save-only (XPS, SVG, TIFF, PNG…) | `.docx` + `.pdf` only. Plan adds HTML/MD export, PDF→DOCX, DOCX→Image | **Gap** — no DOC / ODT / RTF / EPUB |
| **Mail merge** | Full `MailMerge` + merge regions + master-detail + **LINQ Reporting Engine** (C#/LINQ syntax, dynamic charts, grouping/sorting/filtering) | `Replace("{{key}}")` token replace only. **No `FluentDocx.Template` project exists** despite `docs/features.md` §1 claiming one | **Major gap** |
| **Fonts** | Full substitution engine (`FontSubstitutionRule` family), font sources from memory (`MemoryFontSource`), embedding metadata + licensing rights | `FontHelper` planned in Task 0.2, **not built** | **Gap** — no substitution engine; blocks PDF fidelity |
| **Layout / PDF fidelity** | Own engine mimicking Word | QuestPDF | **Fundamental gap** — see §1.1 |
| **Fields** | ~85 field classes + `FieldBuilder`, `IFieldDatabaseProvider`, barcode generation | ~45 planned (Task 1.1); `WordField` + `WordFieldKind` enum landed, no `FieldCodeParser` | Close |
| **TOC / index** | TOC, TOA, INDEX, TC, TA + `Aspose.Words.Bibliography` | TOC only (Task 1.5, not started) | Gap — no index, no bibliography |
| **Footnotes / endnotes / comments** | `Aspose.Words.Notes`: `Footnote`, `Endnote`, separators, options + `Comment`, `CommentRangeStart/End` | Task 1.3 — footnotes/endnotes uncommitted, **`WordComment` does not exist** | In progress |
| **SDT / content controls** | Full `SdtType` enum (18 members), `CustomXmlPart`, `XmlMapping`, `SmartTag` | Task 1.7 (not started) | Close |
| **Tables** | `Table`, `Row`, `Cell`, `RowFormat.HeadingFormat`, `CellFormat`, merge, auto-fit | Covered — borders, shading, col-span, repeat header | **Parity** |
| **Tracked changes** | `StartTrackRevisions`, `Revisions`, `AcceptAllRevisions`, `IRevisionCriteria` | Task 3.1 (not started) | Close |
| **Compare / merge documents** | `Document.Compare`, `AppendDocument`, `AdvancedCompareOptions`, granularity control | Tasks 2.1 / 2.3 (not started) | Close |
| **Math (OMML)** | `Aspose.Words.Math.OfficeMath`, matrices, nested equations | none | Gap |
| **Custom XML parts** | `CustomXmlPart`, `CustomXmlPartCollection`, `XmlMapping` | none | Gap |
| **SmartArt** | Render-only, **not model-editable**; Cycle/Hierarchy/Pyramid only partially rendered | none | Gap (Aspose partial too) |
| **PDF compliance** | `PdfSaveOptions` with PDF/A, PDF/UA, `PdfEncryptionDetails`, `PdfPermissions` | none | Gap |
| **Encryption** | Per-format algorithms (ECMA-376 AES128+, AES256+SHA256, RC4-40); **unavailable for RTF/HTML/MHTML/images** | none | Gap |
| **Redaction** | **Not found** — `/redaction/` 404s, no feature in the Words docs | Task 3.2 (not started) | **FluentDocx exceeds Aspose.Words** |
| **Licensing** | $1,679 – $83,950 perpetual; no free tier; trial watermarks **and caps documents at a few hundred paragraphs** | Free; 2 dependencies | **FluentDocx wins** |

---

## 3. Three things that block the v6 plan as written

### 3.1 Tasks 4.3, 4.4 and 3.3 are unbuildable under the current dependency rule

| Task | Needs | Plan names a package? |
|---|---|---|
| 4.3 PDF → DOCX | PDF content-stream parser | **No** |
| 4.4 DOCX → Image | Rasterization engine | **No** |
| 3.3 Digital signatures | Crypto library (PKCS#7) | **No** |

`CLAUDE.md:22` requires "no paid NuGet package, no external system binary", and `CLAUDE.md:78` guards that `dotnet list package` shows **only OpenXml + QuestPDF**. Current state confirms only those two.

Aspose solves all three with SkiaSharp + its own engine — a dependency FluentDocx has deliberately excluded. **These tasks cannot be implemented as scoped.**

### 3.2 "Each feature is a separate project" conflicts with the repo

The plan's Key Architectural Decisions put each feature in its own assembly — implying 12+ new projects against the current 8-project solution, with no statement about packaging or public API surface.

### 3.3 The plan already contradicts itself on the Abstractions boundary

The plan places `IElementVisitor` in `FluentDocx.Abstractions`. It actually lives at `FluentDocx/Internal/IElementVisitor.cs` and takes a `QuestPDF.Infrastructure.IContainer?` second parameter — so the Abstractions assembly is **already coupled to QuestPDF**, contradicting the plan's own `IPdfExporter`-behind-an-interface (DIP) decision.

Note also: `FluentDocx.Internal/` exists as a directory but is **not** listed in `FluentDocx.slnx`.

---

## 4. Where FluentDocx is ahead

**Redaction (Task 3.2)** has no counterpart in Aspose.Words — the docs' `/redaction/` page 404s and no redaction feature was found anywhere in the Words documentation. (Aspose may offer it in the sibling `Aspose.PDF` product; **[unverified]** — not checked.)

This is a genuine differentiator, not parity. It is also the one v6 task that is *not* an Aspose clone.

---

## 5. Current implementation status

| Phase | Status |
|---|---|
| 0.1 Abstractions | Done — 17 `I*.cs`, `DocResult.cs`, exceptions, results, validation |
| 0.2 Internal | **Partial** — 8 of ~26 helpers (`ColorHelper`, `GuidHelper`, `MathHelper`, `SerializationHelper`, `StreamHelper`, `StringHelper`, `XmlHelper`, `ZipHelper`) |
| 0.3 Commands | **Partial** — `ICommand`, `CommandFactory`, `CommandPipeline`, Merge/Convert/ExtractContent commands. No `CommandStack`/undo-redo |
| 0.4 Events | **Partial** — core events + `EventAggregator`. Missing `IEventSubscriber`, `EventDispatcher`/`Bus`/`Router`/`Filter` |
| 1.1 WordField | **Partial** — `WordField` + kind enum; no `FieldCodeParser` / `FieldResultRenderer` |
| 1.2 WordBookmark | Done (model + serialization); no `WordBookmarkRange` / `BookmarkManager` |
| 1.3 Footnotes/Endnotes | **In progress, uncommitted** — no `WordComment` at all |
| 1.4 – 1.9 | Not started |
| Phases 2 – 6 | Not started |

---

## 6. Research caveats

Could **not** be verified (pages 404'd or the page did not enumerate members):

- `FieldType`, `ShapeType`, `ChartType`, `ChartSeriesType` enum member names
- PDF → DOCX fidelity caveats (dedicated page 404s)
- DRM support
- AI-powered features (Summarize / Translate / Grammar) — topics exist, no API names or local-vs-cloud statement
- `CombineDocuments`, `ConvertToFixedLayout`, `RemoveRevisionData`

Aspose's own docs are internally inconsistent on format count: "over 35" in body text, "more than 40" in the FAQ, 46 tabulated.

---

## 7. Recommendation

The v6 plan should be rewritten around **what is reachable under the two-package rule**, not around Aspose's type list. Concretely:

1. **Drop or re-scope Tasks 4.3, 4.4, 3.3** — they need dependencies the project excludes. Either accept a new dependency (changing `CLAUDE.md`) or defer them explicitly.
2. **Decide the mail-merge question first.** It is the largest functional gap and `docs/features.md` already promises a `FluentDocx.Template` assembly that does not exist. Either build it or correct the docs.
3. **Add an explicit out-of-scope section** listing deferred Aspose capabilities (DOC/ODT/RTF/EPUB, SmartArt, OMML, custom XML parts) so absence is a decision, not an oversight.
4. **Stop claiming "feature parity".** Claim *DOM feature coverage* and be explicit that PDF output fidelity is bounded by QuestPDF, not by the object model.
5. **Fix the Abstractions/QuestPDF coupling** before it spreads further.
6. **Delete the padding.** Phase 5 duplicates Phase 1; the benchmark file list is not a plan.

---

## Appendix — sources fetched

| URL | What it gave |
|---|---|
| `docs.aspose.com/words/net/product-overview/` | Load/save format lists, "single .NET assembly", DOM framing, no-Word statement |
| `docs.aspose.com/words/net/supported-document-formats/` | Full 46-format load/save table incl. save-only and load-only splits |
| `docs.aspose.com/words/net/features/` | Feature matrix by platform |
| `docs.aspose.com/words/net/system-requirements/` | .NET versions, OS list, "no third-party product needed" |
| `docs.aspose.com/words/net/licensing/` | Trial watermark + few-hundred-paragraph cap, 30-day temporary license, `SetLicense` mechanics |
| `docs.aspose.com/words/net/programming-with-documents/` | Complete feature-area table of contents |
| `docs.aspose.com/words/net/aspose-words-document-object-model/` | DOM vs builder, `Node`/`CompositeNode` hierarchy |
| `docs.aspose.com/words/net/convert-a-document/` | Conversion matrix, `LoadFormat`/`SaveFormat` model |
| `docs.aspose.com/words/net/rendering/` | Own layout engine, "almost exactly" hedge |
| `docs.aspose.com/words/net/protect-or-encrypt-a-document/` | Four protection features + **Mark as Final / Restrict Access unsupported** |
| `docs.aspose.com/words/net/encrypt-a-document/` | Per-format encryption algorithms, unsupported formats |
| `docs.aspose.com/words/net/working-with-smartart-cold-rendering/` | SmartArt partial support, per-group fidelity gaps |
| `docs.aspose.com/words/net/low-code/` | LowCode scope and its "cannot change document structure" limit |
| `reference.aspose.com/words/net/` | 31-namespace inventory |
| `reference.aspose.com/words/net/aspose.words/document/` | Full `Document` method + property list |
| `reference.aspose.com/words/net/aspose.words.fields/` | ~85 field classes + field infrastructure |
| `reference.aspose.com/words/net/aspose.words.tables/` (+ `table`, `rowformat`, `cellformat`) | Table/Row/Cell member lists |
| `reference.aspose.com/words/net/aspose.words.drawing/` (+ `.drawing.charts/`) | Shape/textbox/OLE classes; chart classes + enum names |
| `reference.aspose.com/words/net/aspose.words.saving/` | All `*SaveOptions` classes, PDF enums, signature/encryption types |
| `reference.aspose.com/words/net/aspose.words.markup/` (+ `.sdttype/`) | SDT/SmartTag/CustomXml classes; full `SdtType` member list |
| `reference.aspose.com/words/net/aspose.words.math/`, `/notes/`, `/fonts/`, `/properties/`, `/comparing/` | OfficeMath, footnotes/endnotes, font substitution, properties, compare options |
| `products.aspose.com/words/net/` | Marketing feature blocks; ARM support, OS matrix |
| `purchase.aspose.com/pricing/words/family/` | All tier names and USD prices |
| `nuget.org/packages/Aspose.Words/` and `/26.11.0` | Version 26.11.0, TFMs, **SkiaSharp + DI + CodePages dependencies**, 96.74 MB, no OSS license |

Pages that 404'd: `/redaction/`, `/faqs/`, `/pdf-to-docx/`, and the PDF→DOCX fidelity page.