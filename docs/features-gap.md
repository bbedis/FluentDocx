# FluentDocx vs. Aspose.Words for .NET — Feature Gap Analysis

**Date:** 2026-12-05 (Aspose-side re-verification 2026-12-06)

> **Correction note (2026-12-12).** This is a dated comparison record and is left intact. Its
> statements about FluentDocx's PDF engine were true on the measurement date only: **QuestPDF was
> removed 2026-12-09** (v7 Phase G task 5) and `.pdf` export now runs on the **Skia layout
> engine** — the same kind of engine Aspose.Words bundles. The "Fundamental gap" §1.1 describes
> has narrowed accordingly; the font-metrics residue against Word is open by decision (Phase G §23).
**Compared against:** `docs/superpowers/plans/2026-12-05-fluentdocx-v6-features.md` ("Full Implementation Plan to Reach Feature Parity with Aspose.Words for .NET") — **deleted 2026-12-06** as superseded by `2026-12-06-fluentdocx-v7-plan.md`. Recover it with `git show 27b98a6:docs/superpowers/plans/2026-12-05-fluentdocx-v6-features.md`. The v6-specific findings below (§1.2, §3, §7) are retained as the record of *why* it was rejected; its subject is no longer in the tree.
**Aspose.Words version researched:** 26.11.0 (NuGet, published 2026-11-10)

> **Provenance.** The Aspose.Words column was retrieved live from `docs.aspose.com`, `reference.aspose.com`, `products.aspose.com`, `purchase.aspose.com` and `nuget.org` on 2026-12-05, then **re-verified the same day in a second pass** that resolved every previously **[unverified]** item via `reference.aspose.com` enum pages and Context7 (`/websites/reference_aspose_words_net`). `WebSearch` remained unavailable throughout, so this is fetch-driven, not search-driven. The v6 column was read from the plan file and cross-checked against the repo.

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
| **Fields** | `FieldType` enum: **97 members** (verified 2026-12-06) spanning dates, counts, cross-refs, TOC/index entries, numbering, mail merge, barcodes (3), form fields, conditionals/formulas, metadata, WordArt-style misc; ~107 `Field*`-prefixed classes (~90 concrete field impls) + `FieldBuilder`, `FieldArgumentBuilder`, `IFieldDatabaseProvider`, `IFieldResultFormatter`, `IBarcodeGenerator` | ~45 planned (Task 1.1); `WordField` + a 27-member `WordFieldKind` landed (`78f1218`), emitted as a canonical begin/code/separate/result/end run sequence in `.docx` and rendered as text in PDF. No `FieldCodeParser`, no `IFieldDatabaseProvider` | Close |
| **TOC / index** | TOC, TOA, INDEX, TC, TA + `Aspose.Words.Bibliography` | TOC only (Task 1.5, not started) | Gap — no index, no bibliography |
| **Footnotes / endnotes / comments** | `Aspose.Words.Notes`: `Footnote`, `Endnote`, separators, options + `Comment`, `CommentRangeStart/End` | Task 1.3 — `WordFootnote` / `WordEndnote` / `WordComment` landed with part writers and both serializers (`bda7d3e`, `895fd47`). No separator control; a note or comment anchors a whole paragraph, not an arbitrary run range | Close |
| **SDT / content controls** | Full `SdtType` enum (18 members), `CustomXmlPart`, `XmlMapping`, `SmartTag` | Task 1.7 (not started) | Close |
| **Tables** | `Table`, `Row`, `Cell`, `RowFormat.HeadingFormat`, `CellFormat`, merge, auto-fit | Covered — borders, shading, col-span, repeat header | **Parity** |
| **Tracked changes** | `StartTrackRevisions`, `Revisions`, `AcceptAllRevisions`, `IRevisionCriteria` | Task 3.1 (not started) | Close |
| **Compare / merge documents** | `Document.Compare`, `AppendDocument`, `AdvancedCompareOptions`, granularity control | Tasks 2.1 / 2.3 (not started) | Close |
| **Math (OMML)** | `Aspose.Words.Math.OfficeMath`, matrices, nested equations | none | Gap |
| **Custom XML parts** | `CustomXmlPart`, `CustomXmlPartCollection`, `XmlMapping` | none | Gap |
| **SmartArt** | Render-only, **not model-editable**; Cycle/Hierarchy/Pyramid only partially rendered. Corroborated: the `ShapeType` enum (~248 members, verified 2026-12-06) has **no SmartArt and no Canvas member** | none | Gap (Aspose partial too) |
| **Shapes / charts** | `ShapeType`: ~248 members (auto-shapes, arrows, connectors, callouts, flowchart, WordArt text effects); charts are **model-editable** — `ChartType` has **42 members** including Treemap, Sunburst, Histogram, Pareto, BoxAndWhisker, Waterfall, Funnel; `Chart`/`ChartSeries`/`ChartDataPoint` object model | none | Gap |
| **AI features** | `Aspose.Words.AI` namespace (verified 2026-12-06): `AiModel.Create(AiModelType.GeminiFlashLatest).WithApiKey(...)`, `OpenAiModel` with `.WithOrganization/.WithProject`; `CheckGrammar(Document, CheckGrammarOptions)`, `Summarize(Document[, SummarizeOptions])`, `Translate(Document, Language)`. **Cloud-based** — requires a provider API key; not a local model | none | Gap (out of scope under the zero-dependency rule) |
| **PDF compliance** | `PdfSaveOptions` with PDF/A, PDF/UA, `PdfEncryptionDetails`, `PdfPermissions` | none | Gap |
| **Encryption** | Per-format algorithms (ECMA-376 AES128+, AES256+SHA256, RC4-40); **unavailable for RTF/HTML/MHTML/images**. **No DRM/RMS feature exists in Aspose.Words** — searched docs + reference + Context7 on 2026-12-06; the only protection surface is per-format password encryption (`*SaveOptions.Password`, `LoadOptions`, `ProtectionType`, `WriteProtection`) plus `UnsupportedEncryptionException` on load | none | Gap |
| **Redaction** | **Not found** — `/redaction/` 404s, no feature in the Words docs | Task 3.2 (not started) | **FluentDocx exceeds Aspose.Words** |
| **Licensing** | $1,679 – $83,950 perpetual; no free tier; trial watermarks **and caps documents at a few hundred paragraphs** | Free; 2 dependencies | **FluentDocx wins** |

---

## 3. Three things that block the v6 plan as written

### 3.1 Tasks 4.3, 4.4 and 3.3 were unbuildable under the dependency rule — resolved 2026-12-06

| Task | Needs | Resolution |
|---|---|---|
| 3.3 Digital signatures | Crypto library (PKCS#7) | **In scope.** `System.Security.Cryptography.Pkcs` 11.0.0 — MIT, Microsoft first-party. `SignedCms` signs and verifies CMS/PKCS#7 |
| 4.3 PDF → DOCX | PDF content-stream parser | **In scope.** `PdfPig` 0.1.16 — Apache-2.0. Extracts text, per-glyph geometry and images |
| 4.4 DOCX → Image | Rasterization engine | **Built 2026-12-13 (§G.2).** `SkiaSharp` 4.159.0 — MIT; `WordDocument.ToImages()` |

The obstacle was `CLAUDE.md`'s "Allowed deps only: `DocumentFormat.OpenXml` + `QuestPDF`. Nothing else." **That rule has been amended** (2026-12-06) to permit each package above, tied to the feature that requires it. "No paid NuGet package, no external system binary" is unchanged and was never what blocked these three.

Two consequences worth recording now rather than discovering later:

- **`SkiaSharp` makes output platform-specific.** It ships native assets (`SkiaSharp.NativeAssets.macOS`, `.Win32`, `.Linux`, …) inside NuGet packages. Aspose.Words makes the same trade-off, but a consumer who only writes `.docx` should not have to download a rasterizer — which is why `FluentDocx.Conversion` is proposed as a sibling assembly rather than an addition to the core. *(Resolved 2026-12-12: no sibling assembly was created — `SkiaSharp` was already in the core by Phase G task 5 and `PdfPig` landed there with zero transitive dependencies, so the weight argument stopped separating the two. Conversion lives in core; the public seam is `IPdfImporter`.)*
- **`PdfPig` extracts geometry, not layout semantics.** PDF → DOCX will be a *reconstruction* from text positions, not a faithful round-trip. Aspose publishes no fidelity statement for its own conversion path (§6), so the gap size is unknown on either side.

### 3.2 "Each feature is a separate project" conflicts with the repo

The plan's Key Architectural Decisions put each feature in its own assembly — implying 12+ new projects against a solution that already has **9**, with no statement about packaging or public API surface.

The count is itself unstable and should not be trusted as a baseline: `FluentDocx.Internal/` existed on disk but was absent from `FluentDocx.slnx` until an uncommitted edit added it on 2026-12-05. That edit is now recommended for reversal, because the project it names is unreachable — see §5, row 0.2.

### 3.3 The Abstractions boundary — corrected 2026-12-05

> **Correction.** This section was written against a tree that predates commits `1d631fc`–`0662c01`. Its central claim — that the Abstractions assembly is coupled to QuestPDF — is **false of the current code**. Left here struck-through-in-substance rather than deleted, so the record of what was believed stays intact.

The original finding was that the plan puts `IElementVisitor` in `FluentDocx.Abstractions` while the real one lives in `FluentDocx/Internal/` and takes a `QuestPDF.Infrastructure.IContainer?` parameter.

What was there at the time of writing was **two** `IElementVisitor` types:

| | `FluentDocx.Abstractions.IElementVisitor` *(now deleted)* | `FluentDocx.Model.IElementVisitor` *(the keeper)* |
|---|---|---|
| Visibility | `public` | `internal` |
| Signature | type-erased — `Visit(object, object?)` | typed overloads per element |
| QuestPDF | none | `IContainer?` parameter |
| Implementers | **zero** | both `BodyVisitor` classes |

So the public boundary was clean — no QuestPDF or Open XML type escapes through Abstractions, and the DIP decision holds. The defect was the **name collision**: two same-named interfaces with different shapes, one of them dead. That ambiguity is what caused this section to misread the boundary in the first place.

**Resolved (2026-12-05): the Abstractions placeholder is deleted.** It could not have served its stated purpose where it sat. A visitor over `WordParagraph` / `WordTable` cannot be typed inside `FluentDocx.Abstractions` without a circular dependency on `FluentDocx.dll`, which references it — so the plan's own Task 0.1 sketch was unimplementable as written. The type-erased shape that got committed instead forces every implementer to cast straight back to concrete types, and carried no overload for `WordField`, `WordBookmark`, `WordComment`, `WordFootnote` or `WordEndnote`. One visitor now exists, at `FluentDocx/Internal/IElementVisitor.cs`; the v6 plan's Task 0.1 and `docs/solid-audit.md` have both been corrected to match.

`FluentDocx.Internal/` was also missing from `FluentDocx.slnx` — it built only transitively via `FluentDocx.Commands`. It was added to the solution on 2026-12-05 on the strength of this note.

> **Retracted (2026-12-06).** That was the wrong call. The project is unreachable by construction — every one of its eight types is `internal`, its csproj has no `InternalsVisibleTo`, and a repo-wide grep for all eight names returns zero consumers. Adding it to the solution made a dead project first-class instead of exposing it as dead. The `.slnx` edit is pending reversal; see §5, row 0.2.

---

## 4. Where FluentDocx is ahead

**Redaction (Task 3.2)** has no counterpart in Aspose.Words — the docs' `/redaction/` page 404s and no redaction feature was found anywhere in the Words documentation. (Aspose may offer it in the sibling `Aspose.PDF` product; **[unverified]** — not checked.)

This is a genuine differentiator, not parity. It is also the one v6 task that is *not* an Aspose clone.

---

## 5. Current implementation status

> **Corrected twice.** 2026-12-05 against `main` @ `0662c01`, when the earlier version of this table was found to predate the notes and comment commits and report them as absent. **2026-12-06** against the current working tree, when rows 0.1-0.4 were found to misstate the code in the other direction — each carried a "Correction" note recording what it previously claimed. Rows 0.1 and 0.2 were wrong because of a counting error (root-level `I*.cs` only, missing `Validation/` and `Exceptions/`) and an unverified assumption (that a helper assembly with a `using` directive was actually consumed).

**Verified, not asserted.** `dotnet test --collect:"XPlat Code Coverage"` on the current tree: **544 tests pass, 0 fail, 0 skipped** (521 `FluentDocx.Tests` + 23 `FluentDocx.CvStudio.Tests`, net10.0). Line coverage **99.6%** for `FluentDocx` and **100%** for `FluentDocx.Abstractions`; branch coverage 89.5%. `dotnet list package` on the core library still returns only OpenXml 3.5.1 + QuestPDF 2026.9.2, so the dependency guard holds.

| Phase | Status |
|---|---|
| 0.1 Abstractions | **Done, mostly unexercised** — 28 source files: **20** public interfaces (17 in the root namespace, 3 in `Validation/`), `DocResult<T>` + a non-generic `DocResult`, **5** exception types, 4 validation value types. Only 4 of the 20 (`IDocxLoader`, `IDocxRedactor`, `IDocxSerializer`, `IPdfExporter`) have implementers; the other **16** have zero. The five `DocException` types are **never thrown anywhere in the repo** — zero throw sites. (`IElementVisitor.cs` deleted — see §3.3.) *Corrected 2026-12-06: the earlier row said "15 files / 17 interfaces / 4 exception types"; that counted only root-level `I*.cs` and missed `Validation/` and `Exceptions/` entirely.* |
| 0.2 Internal | **Dead** — 8 helpers, 584 lines. All declared `internal`, csproj has no `InternalsVisibleTo`, so `FluentDocx.Commands` — its only referencer — **cannot see a single type**. Zero consumers repo-wide. Not referenced by any test project, so its 584 lines are invisible to the coverage gate, which is why the dead code survived. Its `FluentDocx.Internal` namespace **collides** with the core library's own namespace of the same name (`FluentDocx/Internal/RunPropertyMapper.cs`), so `using FluentDocx.Internal;` resolves differently depending on which assembly a file is in. Two helpers duplicate live API (`ColorHelper.ParseHexColor` vs the public `WordColor.FromHex`; `MathHelper.PointsToHalfPoints` vs `RunPropertyMapper.FontSizeHalfPoints`), and `StringHelper.EscapeXml` contradicts the serializer's documented design — *"Text escaping … is handled by the SDK — we never hand-escape"* (`OpenXmlDocxSerializer.cs:13-14`). *Corrected 2026-12-06: the earlier row said "consumed by `OpenXmlDocxSerializer`". False — that file has a `using FluentDocx.Internal;` and uses nothing from it.* |
| 0.3 Commands | **Scaffold, and broken** — `ICommand`, `CommandFactory`, `CommandPipeline`, 3 commands. No consumer, no test. `CommandFactory.Create("merge")` **throws `MissingMethodException`**: `CommandFactory.cs:33` calls `Activator.CreateInstance(type)`, which requires a parameterless ctor, while all three commands have required-parameter ctors (`MergeDocumentsCommand(params string[] paths)` and others). `Create` also returns `object`. Each command re-implements an existing `WordDocument` method rather than adding capability. `FluentDocx.Commands.csproj:25` references `DocumentFormat.OpenXml`; **zero** source files in the project use it |
| 0.4 Events | **Scaffold, and broken** — 9 concrete event types + `IEventPublisher` + `EventAggregator`. No consumer, no test. `IEventPublisher.Publish<T>()` does `Activator.CreateInstance(typeof(T))` (`EventAggregator.cs:86`) while every concrete event type has a required-parameter ctor — so the generic publish path, *the entire reason the interface is generic*, **throws for every event in the library**. `Publish` swallows subscriber exceptions in a bare `catch { }` (`EventAggregator.cs:73-79`). `Unsubscribe` exists on `EventAggregator` but not on `IEventPublisher`, so an interface-dependent consumer cannot unsubscribe |
| 1.1 WordField | **Done** — `WordField` + 27-member `WordFieldKind`, canonical field-char sequence in `.docx`, text rendering in PDF. No `FieldCodeParser` / `FieldResultRenderer` |
| 1.2 WordBookmark | **Done** — model + `bookmarkStart`/`bookmarkEnd` with a shared id. Cannot yet wrap a range of *existing* runs; it emits its own paragraph |
| 1.3 Footnotes / Endnotes / Comments | **Done** — all three types, dedicated notes and comments parts, both serializers (`bda7d3e`, `895fd47`) |
| 1.4 – 1.9 | **Not started** — form fields, TOC, drawings, SDTs, OLE, VBA |
| Phases 2 – 6 | **Not started** |

**Public-API gap worth noting:** `WordDocument` exposes `AddFootnote`, `AddEndnote` and `AddComment`, but has no adder for fields or bookmarks — `AddElement` is `internal`, so those two are reachable only through `AddElements([...])`.

### 5.1 The type-erased contract layer is not neutral — it is actively harmful

Four interfaces are declared twice: type-erased in `FluentDocx.Abstractions` (`void Serialize(object document, Stream target)`) and typed in `FluentDocx/Serialization/` (`void Serialize(WordDocument doc, Stream target)`), the typed one deriving from the erased one. Both live in the same assembly as `WordDocument`. Verified consequences:

- **The typed interface is unreachable through the factory.** `WordDocument.cs:22-23` holds `Func<Abstractions.IDocxSerializer>` / `Func<Abstractions.IPdfExporter>`, so the call at `WordDocument.cs:523` — `_docxFactory().Serialize(this, stream)` — binds to the **erased** member and boxes `this`, which the serializer immediately unboxes (`OpenXmlDocxSerializer.cs:19-22`). The typed overload is never reached through the factory.
- **`Redact` is a trap.** `WordDocument.cs:722` hard-downcasts: `var redactor = (Serialization.IDocxRedactor)Serializers.Redactor();`. A user who assigns a legitimately type-erased-only redactor to `Serializers.Redactor` gets `InvalidCastException`.
- **The unimplemented members are codified as correct.** All three redactors throw `NotImplementedException` from the erased `Redact(Stream, Stream)`, and `FluentDocx.Tests/Serialization/RedactorInterfaceTests.cs` **asserts the throw as expected behaviour**. A test suite is currently protecting a member no implementer wants.
- **The erasure is not load-bearing.** Its claimed benefit — swapping serializers — is delivered by `Serializers.Docx` / `.Pdf`. Those could be `Func<Serialization.IDocxSerializer>` with no loss. What the erasure adds is an assembly, a NuGet package, and a cast.

The fair counter-argument is that type erasure is legitimate when the implementer genuinely cannot see the concrete type: a plugin assembly, a wire boundary, a DI service key. None of those exists here — `Serializers` is a static global inside the same assembly, all four implementers are in the same assembly, and the only consumer of the erased form is `WordDocument` itself, which then un-erases it.

A related defect: `Serializers` exposes `public static` **mutable** properties (`Serializers.cs:13-22`) — process-global and unsynchronized, contradicting the v6 plan's own Key Architectural Decision #8 ("No global state"). The two access paths are also inconsistent: `Serializers.Docx` is captured into `WordDocument`'s constructor, so setting it afterwards silently does not affect existing documents, while `Serializers.DocxLoader()` is read at call time.

### 5.2 Other verified defects in the current tree

- `FluentDocx.Tests/Diag.cs` — 30 lines that write `/tmp/diag_out.txt` and contain **zero `Assert.` calls**. A diagnostic that asserts nothing is not a test.
- `FluentDocx.CvStudio/FluentCvBuilder.cs:219` — the error message tells the user to call `FluentCvBuilder.AddRenderer()`, **a method that does not exist anywhere in the repo**. `ResolveRenderer` maps only `CvLayoutPreset.ReferenceTemplate` to a renderer; every other preset falls through to that message.
- `docs/solid-audit.md` is stale — it quotes 206/206 and 97/97 test counts and a "≥70%" coverage target, against `CLAUDE.md`'s ≥95% rule and the current 544 passing tests.
- `FluentDocx/Internal/IElementVisitor.cs` declares `namespace FluentDocx.Model` while its sibling `RunPropertyMapper.cs` declares `namespace FluentDocx.Internal` — the same folder, two namespaces, neither matching the folder name.

---

## 6. Research caveats

**Resolved 2026-12-06** (second pass — enum pages + Context7):

- ~~`FieldType`, `ShapeType`, `ChartType`, `ChartSeriesType` enum member names~~ → **verified**: `FieldType` 97 members, `ShapeType` ~248, `ChartType` 42, `ChartSeriesType` 44 (adds `ParetoLine` and `RegionMap` beyond `ChartType`'s set).
- ~~DRM support~~ → **no DRM feature exists in Aspose.Words**; only per-format password encryption (see §2 Encryption row).
- ~~AI-powered features~~ → **confirmed**: `Aspose.Words.AI` namespace, cloud-based via provider API keys (`AiModel` / `OpenAiModel`, `AiModelType.GeminiFlashLatest`, `CheckGrammar` / `Summarize` / `Translate`). Not a local model — out of FluentDocx's dependency rule by construction.
- ~~`CombineDocuments`, `ConvertToFixedLayout`, `RemoveRevisionData`~~ → **do not exist on `Document` under those names**. Nearest real API: `AppendDocument(Document, ImportFormatMode[, ImportFormatOptions])` + `IDocumentMergerPlugin`, `UpdatePageLayout()`, `AcceptAllRevisions()` / `Revisions` / `RevisionsView`.

**Still open:**

- PDF → DOCX fidelity caveats — the dedicated page still 404s. The conversion path itself is real and verified (`new Document(pdfPath)` → `Save(docx, OoxmlSaveOptions)`), but Aspose publishes **no fidelity/limitations statement** for it, so the gap size is unknown.
- `ChartSeriesType` full member list — verified count (44) and groups, members enumerated by category only.
- Whether Aspose.PDF (sibling product) offers redaction — **[unverified]**, not checked; §4's claim covers Aspose.Words only.

Aspose's own docs are internally inconsistent on format count: "over 35" in body text, "more than 40" in the FAQ, 46 tabulated.

---

## 7. Recommendation

**Status of these recommendations, 2026-12-06.** Nine were made; eight have been acted on or superseded. Recorded so the reasoning survives rather than being silently overwritten.

| # | Recommendation | Outcome |
|---|---|---|
| 1 | Drop or re-scope Tasks 4.3, 4.4, 3.3 | **Superseded.** The dependency rule was amended instead of the tasks being dropped — all three are in scope (§3.1) |
| 2 | Decide the mail-merge question first | **Decided — in.** The template engine is the highest-value work after the collapse |
| 3 | Add an explicit out-of-scope section | **Done** — `docs/features.md` §6 |
| 4 | Stop claiming "feature parity" | **Accepted, and sharpened.** FluentDocx is a `.docx` engine; PDF export is a *feature* of it, not its purpose. Output fidelity is bounded by QuestPDF and is stated, not fixed |
| 5 | Fix the QuestPDF coupling | **Done — v7 §B.3, 2026-12-06.** See below |
| 6 | Delete the padding | **In progress** — the plan is being rewritten around the corrected scope |
| 7 | Remove the assemblies that earn nothing | **Decided — all four deleted**, `Abstractions` included |
| 8 | Decide the type-erased contract question | **Decided — collapsed.** The erasure goes with `Abstractions`; `Serializers` repoints at the typed interfaces |
| 9 | Correct `docs/features.md` | **Done** — rewritten 2026-12-06, separating verified reality from planned work |

**Item 5 — resolved 2026-12-06 by v7 §B.3.** The duplicate interface was gone, but the real coupling was elsewhere: **13** files under `FluentDocx/Model/` referenced `QuestPDF.Infrastructure.IContainer`, most often in `WordElement.Accept`, and `OpenXmlDocxSerializer.cs` had **11** `public void Visit` methods that all took `IContainer? _` and discarded it. The DOCX path was compile-time coupled to a PDF type it never used.

`Model/` now names `IRenderTarget` — a render-target abstraction the model owns and knows nothing about — and `Serialization/QuestPdfRenderTarget` is the PDF exporter's implementation over its container. No file under `Model/` references QuestPDF. The downcast back to `IContainer` happens once, in `QuestPdfExporter.BodyVisitor`, in the layer that already references the engine.

The note that followed this paragraph — that the defect cost design purity but not roadmap flexibility, since PDF export is a feature rather than the goal (§1.1) — was right, and is why it was scheduled inside Phase B rather than ahead of it.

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
| `reference.aspose.com/words/net/aspose.words.fields/fieldtype/` *(2026-12-06)* | `FieldType` — 97 members, grouped by category |
| `reference.aspose.com/words/net/aspose.words.drawing/shapetype/` *(2026-12-06)* | `ShapeType` — ~248 members; no SmartArt/Canvas member; DrawingML-compliance caveat on 7 snip/round-corner types |
| `reference.aspose.com/words/net/aspose.words.drawing.charts/charttype/` + `/chartseriestype/` *(2026-12-06)* | `ChartType` — 42 members; `ChartSeriesType` — 44 members; charts model-editable |
| Context7 `/websites/reference_aspose_words_net` *(2026-12-06)* | `Aspose.Words.AI` API surface (`AiModel`, `OpenAiModel`, `CheckGrammar`/`Summarize`/`Translate`, API-key auth); encryption surface (`*SaveOptions.Password`, `LoadOptions`, `UnsupportedEncryptionException`); PDF→DOCX examples; no DRM API found |
| `reference.aspose.com/words/net/aspose.words/document/` *(re-fetched 2026-12-06)* | `AppendDocument`/`UpdatePageLayout` confirmed; `CombineDocuments`/`ConvertToFixedLayout`/`RemoveRevisionData` absent |

Pages that 404'd: `/redaction/` (re-confirmed 2026-12-06), `/faqs/`, `/pdf-to-docx/`, and the PDF→DOCX fidelity page.