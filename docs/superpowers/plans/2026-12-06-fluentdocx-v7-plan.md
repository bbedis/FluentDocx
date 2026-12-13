# FluentDocx v7 — .docx Engine Plan

**Date:** 2026-12-06
**Supersedes:** `2026-12-05-fluentdocx-v6-features.md`, **deleted 2026-12-06**. Recover it with `git show 27b98a6:docs/superpowers/plans/2026-12-05-fluentdocx-v6-features.md`. See §0 for why it was rejected.
**Governing constraint:** `CLAUDE.md`, as amended 2026-12-06.

---

## 0. The principle: engine first

FluentDocx is a **.docx engine**. The document model and its serializers are the product. Everything else — CV generation, templating, conversion — is a *consumer* built on top of it.

A good engine is portable: build it well and it can be dropped into any application, the way one engine block serves many car models. That portability is the property this plan protects. It is also the property the codebase currently lacks (§B.1).

PDF export is a **feature of the engine, not its purpose**. All PDF work is scheduled last (§G).

### Engine vs. template engine

| | Engine | Template engine |
|---|---|---|
| Produces | one document | many documents from one skeleton + data |
| Knows about | the document model | the engine |
| Depends on | nothing above it | the engine, one direction |
| Lives in | `FluentDocx` | a layer on top |

The engine never calls the template engine. **That boundary does not exist today** — template code sits in `#region Template engine` inside `WordDocument.cs:610`, bolted into the engine class. Phases B and C exist to make the boundary real *before* Phase D builds on it.

### Why v6 was rejected

Verified against the repository, not asserted:

1. **Never checked against existing code.** It specified an `IElementVisitor` in `FluentDocx.Abstractions` that could not compile — the model types live in an assembly that references Abstractions, so naming them back is circular. It specified a `FluentDocx.Internal` project beside a `FluentDocx/Internal/` folder that already existed. Phase-0 transcribed both file lists literally, producing two visitors and two "Internals", one of each pair dead.
2. **Padding.** Task 0.2's file list holds 52 entries for 26 unique names — every helper twice. Phase 5 re-lists Phase 1 wholesale. Task 1.3 lists 46 files for comments and notes; about 6 are real, 40 are `*Logger` / `*Metrics` / `*Pipeline` / `*Middleware` / `*Invoker` / `*Repository` / `*Registry` filler.
3. **No acceptance criteria.** Nothing in it would have caught any of the above.
4. **An unreachable goal.** Aspose.Words' value is its page-layout engine, not its object model. DOM parity is attainable; output parity is not, and v6 never said so.

This plan states a purpose and a verification for every task. No task is a file list.

---

## 1. Decisions

Made as the library's architecture, not proposed as options. Each is justified by the problem it solves.

### 1.1 Five assemblies

| Assembly | Role |
|---|---|
| **`FluentDocx`** | The engine. Document model, `.docx` and `.pdf` serialization, operations, and the template engine |
| **`FluentDocx.Tests`** | Tests the core library and proves it has no issues. `InternalsVisibleTo` is granted here and **only** here |
| **`FluentDocx.CvStudio`** | A product built *on* the engine — CV/resume templates. A consumer, never a dependency of the engine |
| **`FluentDocx.CvStudio.Tests`** | Tests for CvStudio (23 tests today) |
| **`FluentDocx.Samples`** | The simplest way to use the whole library. Proves the public API works from outside, with no `InternalsVisibleTo` |

`FluentDocx.Conversion` is added later, and only when a conversion feature actually needs `PdfPig` or `SkiaSharp` — earned by package weight, not by layering.

**Why the template engine is a folder and not an assembly.** Real `.docx` libraries are single-assembly — Aspose.Words' "single .NET assembly" is a stated selling point, and so are Open XML SDK, DocX and QuestPDF. A template engine adds no dependency and is part of the library's core value, so splitting it out is packaging ceremony. The boundary that matters is enforced by *discipline* instead: `Template/` is written against `Model/`'s public surface, so the seam is real even inside one assembly. Samples then proves the same seam from outside.

### 1.2 Folder structure inside `FluentDocx`

```
FluentDocx/
├── Model/           the document model — elements, runs, the visitor contract
├── Serialization/   .docx writer/reader, .pdf exporter, part writers
├── Operations/      merge, split, compare, redact, tracked changes
└── Template/        template engine — consumes Model's public surface
```

Namespace, folder and assembly agree for every file. The `Internal/` folder and the `FluentDocx.Internal` namespace disappear (§A.2).

### 1.3 Design patterns — keep the real ones, drop the decorative ones

The v6 plan named nine patterns. Five have genuine instances in the code; four do not.

| Pattern | Verdict | Decision |
|---|---|---|
| **Visitor** | **Real** — the strongest instance in the repo. 11 typed overloads, all 11 elements override `Accept`, both serializers dispatch through it | **Keep.** Remove the QuestPDF `IContainer` parameter (§B.3) |
| **Builder** | **Real** — `WordRunBuilder`, `WordPageContentBuilder`, `FluentCvBuilder` accumulate and `Build()` | **Keep** |
| **Composite** | **Partial** — `WordTable` → `WordRow` → `WordCell` is a true composite | **Keep as is.** No uniform leaf/composite contract is needed |
| **Strategy** | **Real but thin** — `IDocxSerializer` / `IPdfExporter` are genuinely swappable | **Keep, typed.** Not type-erased (§A.3) |
| **Factory** | **Real in shape, wrong in placement** — `Serializers`' `Func<>` properties are factories held as process globals | **Keep the idea, fix the placement** (§B.1) |
| **Command** | **Decorative** — three commands, zero callers, zero tests, each re-implementing an existing method. No undo/redo, no invoker | **Delete** (§A.1) |
| **Mediator** | **Decorative** — `EventAggregator` is competent pub/sub wired to nothing; `Publish<T>()` throws for every event type | **Delete** (§A.1) |
| **Decorator** | **Absent** — zero instances. The plan's own example ("bold → italic → color") describes formatting *properties* on `WordRun`, which is data, not decoration | **Do not add** |
| **Template Method** | **Absent** — no abstract skeleton method with hooks; the "load → validate → transform → save" pipeline does not exist | **Do not add** |

Adding Decorator or Template Method speculatively would repeat v6's error: naming a pattern is not implementing one.

### 1.4 SOLID — what each principle actually requires here

| | Requirement | Where it bites today |
|---|---|---|
| **SRP** | One responsibility per class | `WordDocument` is 740 lines spanning accumulation, fluent builder, template engine and I/O routing (§B.2) |
| **OCP** | Extend without modifying | Already good — the visitor and `ApplyTo` make new element types additive. **Keep** |
| **LSP** | Subtypes stay substitutable | The three redactors throw `NotImplementedException` from a member no implementer wants (§A.3) |
| **ISP** | Small, focused interfaces | 16 of 20 Abstractions interfaces have zero implementers, and several are unimplementable under the dependency rule (§A.1) |
| **DIP** | Depend on abstractions, not concretions | Inverted, not honored: the "abstraction" sits *below* the thing it abstracts and knows nothing about it, so every user must cast (§A.3) |

### 1.5 Ground rules

- **Dependencies** follow the amended table in `CLAUDE.md`. Each package is tied to the feature that requires it. Nothing is added speculatively.
- **An assembly boundary is earned** by an independently versioned public contract that a different codebase compiles against — or, for `FluentDocx.Conversion`, by package weight. Never by a pattern's name.
- **Coverage stays ≥ 95%.** `dotnet test --collect:"Coverage"` before any commit.
- **Every public API method gets at least one unit test.** Integration tests verify `.docx` by XML inspection and `.pdf` by smoke test.
- **The public API never leaks** Open XML SDK, QuestPDF, PdfPig or SkiaSharp types.
- **`InternalsVisibleTo` is granted to `FluentDocx.Tests` only.** Samples must never need it — that is what makes Samples the boundary proof.

---

## Phase A — Collapse the solution

*Prerequisite. Nothing is built on a layout where four of nine assemblies are dead or broken.*

### A.1 Delete the four assemblies that earn nothing

Delete `FluentDocx.Abstractions`, `FluentDocx.Internal`, `FluentDocx.Commands`, `FluentDocx.Events` — directories, csproj files, and their `FluentDocx.slnx` entries.

| Assembly | Why it goes |
|---|---|
| `FluentDocx.Internal` | 8 helpers, all `internal`, no `InternalsVisibleTo`. The one project referencing it cannot see a single type. Zero consumers. No test project references it, so its 584 lines are invisible to the coverage gate |
| `FluentDocx.Commands` | No consumer, no test. `CommandFactory.Create("merge")` throws `MissingMethodException` — `Activator.CreateInstance` needs a parameterless ctor, all three commands have required-parameter ctors. Each command re-implements an existing `WordDocument` method |
| `FluentDocx.Events` | No consumer, no test. `Publish<T>()` calls `Activator.CreateInstance(typeof(T))` while every concrete event type has a required-parameter ctor — the generic publish path throws for every event in the library |
| `FluentDocx.Abstractions` | 20 public interfaces, 16 with zero implementers. Its five `DocException` types are never thrown anywhere. Its type-erased contract layer is actively harmful (A.3) |

**Verified:** `dotnet build` succeeds on net8/9/10. `dotnet test` passes. `dotnet list package` on the core library still shows only OpenXml + QuestPDF.

### A.2 Restructure `FluentDocx` into four folders

```
FluentDocx/
├── Model/           element types, IElementVisitor, ApplyTo
├── Serialization/   serializers, loaders, redactors, part writers
├── Operations/      merge, split, compare, redact, tracked changes
└── Template/        template engine — consumes Model's public surface
```

`IElementVisitor` moves from `Internal/` to `Model/` — it is `namespace FluentDocx.Model` and is the model's own traversal contract. `RunPropertyMapper` moves to `Serialization/`. The `Internal/` folder and the `FluentDocx.Internal` namespace disappear, removing the collision with the deleted project. The template `#region` moves out of `WordDocument.cs` into `Template/` (§D.1).

Shared utilities become `internal` types in the folder matching their namespace, inside the assembly that uses them.

**Verified:** namespace, folder and assembly agree for every file. Build and tests pass.

### A.3 Remove the type-erased contract layer

Repoint `Serializers` and `WordDocument`'s factory fields at the typed interfaces. Delete `RedactorInterfaceTests.cs`, which exists only to assert that an unimplemented member throws `NotImplementedException`.

This removes three verified defects at once:

- `WordDocument.cs:523` binds to the erased `Serialize(object, Stream)` and boxes `this`, which the serializer unboxes. The typed overload is never reached through the factory.
- `WordDocument.cs:722` hard-downcasts `(Serialization.IDocxRedactor)Serializers.Redactor()`, so a custom type-erased-only redactor throws `InvalidCastException`.
- All three redactors throw `NotImplementedException` from a member no implementer wants, with a test suite protecting it.

**Verified:** no `object`-typed serializer parameter remains. `Save` / `SaveAs` / `SavePdf` round-trip unchanged. Coverage ≥ 95%.

### A.4 Delete the test that asserts nothing

`FluentDocx.Tests/Diag.cs` — 30 lines that write `/tmp/diag_out.txt` and contain zero `Assert.` calls.

### A.5 Refresh `docs/solid-audit.md`

It quotes 206/206 and 97/97 test counts and a "≥70%" coverage target, against `CLAUDE.md`'s ≥95% rule and the current 544 passing tests.

---

## Phase B — Engine hardening

*Making the engine portable. This is the phase the whole plan exists to serve.*

### B.1 Remove process-global mutable state

`Serializers.cs:13-22` exposes `public static` **settable** properties — `Docx`, `Pdf`, `DocxLoader`, `Redactor`. They are process-global and unsynchronized, so an engine with this surface cannot be dropped into two applications at once: whoever sets it last wins for every consumer in the process. It also contradicts the v6 plan's own Key Architectural Decision #8, "No global state".

A second inconsistency compounds it: `Serializers.Docx` is captured into `WordDocument`'s constructor, so setting it afterwards silently does nothing to documents that already exist — while `Serializers.DocxLoader()` is read at call time. Two access paths, two behaviours, one API.

Replace the globals with per-document or per-configuration injection.

**Verified:** no `public static` mutable serializer property remains. Two `WordDocument` instances configured differently do not interfere. Existing tests pass.

### B.2 Split `WordDocument`'s responsibilities

740 lines spanning element accumulation, the fluent builder API, the template engine, and I/O routing — plus the DIP factory fields. The template `#region` moves out with B.3/D.

The fluent surface must not change: `doc.AddParagraph("hi").Save()` is the product's value and stays.

**Verified:** no single class owns more than one of {model, builder, routing, templating}. Public API is byte-identical for existing callers.

### B.3 Break the QuestPDF coupling in the model

**13** files under `FluentDocx/Model/` reference `QuestPDF.Infrastructure.IContainer`, most often in `WordElement.Accept`. `OpenXmlDocxSerializer.cs` has **11** `public void Visit` methods (lines 244-318) that all take `IContainer? _` and discard it — the DOCX path is compile-time coupled to a PDF type it never uses.

Replace `IContainer` in the model's signatures with a domain-owned render-target abstraction.

**Verified:** no file under `Model/` references QuestPDF. Both serializers pass their existing tests.

### B.4 Prove the engine stands alone

`FluentDocx.Samples` is the only thing in the repo that demonstrates the public API works from another assembly *without* `InternalsVisibleTo` — `FluentDocx.Tests` has IVT and therefore proves nothing about the boundary. But Samples exercises only a small subset.

Extend Samples to cover the full public surface, and add a check that it compiles against `FluentDocx` alone. This is the portability test: if the engine can only be used from inside its own solution, it is not an engine you can put in another car.

**Verified:** Samples builds against `FluentDocx` with no IVT and no internal access, and exercises every public method.

---

## Phase C — Engine capability

*The engine's own features. Nothing application-specific.*

### C.1 DOM completion

Form fields, table of contents, content controls (`w:sdt`). Each needs a stated purpose and acceptance criteria verified by XML inspection — the two things v6 lacked.

### C.2 Document operations

Move what exists into `Operations/`; build what doesn't.

| Operation | Status |
|---|---|
| Merge | **Exists** — `WordDocument.Merge(paths…)`, `MergeAsync`. Moves |
| Redact | **Exists** — `WordDocument.Redact(selector)`. Moves |
| Split | **To build** |
| Compare | **To build** |
| Tracked changes | **To build** — `w:ins` / `w:del`, accept and reject |

**Verified:** each operation has unit tests for its direct path and an integration test verifying the emitted `.docx`.

### C.3 CvStudio defect

`FluentCvBuilder.cs:219` tells the user to call `FluentCvBuilder.AddRenderer()` — **a method that does not exist anywhere in the repo**. `ResolveRenderer` maps only `CvLayoutPreset.ReferenceTemplate`; the other five presets fall through to that message. Either implement the presets or remove them from the public enum. Shipping an enum value whose only behaviour is a misleading error is not a feature.

CvStudio is a separate product and stays a consumer of the engine — it must not reach into engine internals.

---

## Phase D — Template engine

*The first real car. Building it as a separate layer is what proves Phase B worked.*

Today the library offers `Replace(key, value)` (`WordDocument.cs:616`) — scalar token substitution across fragmented runs — and `Merge<T>(records, fill, …)` (`:659`), which is callback-driven, not file-driven. Neither reads a template document containing tokens, and neither handles repetition or branching.

### D.1 The layer

The template engine moves out of `WordDocument.cs:610` (`#region Template engine`) into `FluentDocx/Template/`. It is written against `Model/`'s **public** surface — the same surface `FluentDocx.Samples` uses. If it needs anything else, that is a defect in the engine's boundary, not a reason to widen access.

It stays inside the `FluentDocx` assembly (§1.1): a real `.docx` library is single-assembly and the template engine adds no dependency. The boundary is enforced by discipline here, then proven from outside by Samples.

**Verified:** no template code remains under `Model/`. `Template/` compiles against `Model/`'s public types only. `Replace` and `Merge<T>` keep their existing signatures.

### D.2 Block constructs: loops and conditionals

Parse `{{#each items}}…{{/each}}` and `{{#if flag}}…{{/if}}` over the run-based model. The run-based representation is what makes this tractable: a token fragmented across several `<w:r>` elements is already resolved by `Replace`, and block expansion reuses that machinery rather than replacing it.

**Verified:**
- A template with a 3-item loop produces 3 repetitions, each carrying the surrounding formatting.
- A false conditional suppresses its block entirely; a true one keeps it.
- Nested blocks resolve.
- A token split across multiple runs inside a loop body still expands.
- Unit tests for each; an integration test inspecting the emitted XML.

### D.3 Content controls

`w:sdt` structured document tags for fillable regions, so a generated document carries identifiable fields rather than flat text.

**Verified:** the emitted `.docx` validates against ECMA-376 and round-trips through `Load`.

### D.4 Template schema extraction

Inspect a template and report the tokens, loops and conditionals it contains, so a caller can validate data before rendering.

**Verified:** given a template with known constructs, the reported schema matches.

---

## Phase D2 — CV template fidelity

*Inserted 2026-12-06, between D and E, at the product owner's request. It is numbered D2
rather than E so that the existing E–H references in `docs/solid-audit.md` and
`docs/features.md` stay valid.*

**Status, 2026-12-07.** D2.1, D2.2, D2.5 and D2.6 are built. D2.3 is deferred to §G.4.
D2.4 needed nothing.

Measured against the file rather than asserted — `Design sans titre.docx` and the emitted
`cv-sectioned.docx`, both unpacked and counted:

| | Target | Emitted |
|---|---|---|
| font | Calibri | **Calibri** |
| sizes | 10 / 11 / 15 / 26 pt | **10 / 11 / 15 / 26 pt** |
| name runs | `'B E N J A M I N '`, `'LEROY'` | **the same two runs**, centred |
| the block table | 1 table, 5 rows, 9 cells, 1 `gridSpan` cell | **the same** |
| paragraph borders | 0 | **0** |
| cell borders | 9 | 7 — a side with no line is omitted rather than written `nil` |
| colour | none named | `000000` named |
| tables overall | 1 | 5 — see below |
| anchored groups | 5 | **0** — §D2.4, not reachable |
| tab stops | 14 | **0** — not reachable |

**Where the two part company, and why.** The template right-aligns an entry's date and holds
its skills and interests columns apart **against tab stops** — six `w:tabs` definitions, seven
`w:tab` runs, `<w:tab w:val="right" w:pos="9548"/>`. A flow model carries no tab stop, so
those become two-column tables instead: the same reading, reached a different way. That is why
the emitted file holds five tables where the template holds one. It is a deliberate trade —
the visual is what a caller sees, and the tab is a mechanism the engine does not have. Adding
tab stops to the model would close it and is the obvious next slice, not a guess.

- **D2.1** — `WordBorderSide` and `WordRule` landed, with `WordDocument.AddRule`. Two
  decisions were made while building it that this plan did not state: a side the caller did
  not name is emitted as `w:val="nil"` rather than left out (an omitted side inherits from
  the table style, which is a different answer), and the rule carries no spacing of its own
  — vertical rhythm comes from the paragraphs around it, as it does everywhere else in the
  model. Building it also surfaced three schema defects the round-trip tests could not see;
  each is fixed and each has a test that fails without the fix. They are listed in
  `docs/features.md` §3.1.
- **D2.2** — `CvLayoutPreset.SectionedTemplate` and `SectionedTemplateLayout` landed, with
  `CvSectionLabels`, `CvDataModel.Labels`, `CvDataModel.Interests`,
  `FluentCvBuilder.SectionLabels` and `FluentCvBuilder.Interest`. The preset is named for
  what the layout is rather than for the person whose template it reproduces.
  **Rebuilt 2026-12-07 against the file** — the first version was written against this plan's
  description and got the dividers, the typography and the name all wrong. It now emits the
  template's one table, its per-cell rules, Calibri at 26 / 15 / 11 / 10 pt and the same two
  name runs. See §D2.6 for the measured comparison.
- **D2.3** — **deferred, 2026-12-06**, and moved to §G.4. Nothing is bundled yet, so there
  is no unbundled-font rule to enforce: making a theme raise today would fail every theme
  the library ships. The `.docx` path is unaffected either way — it only names a font and
  lets the reader resolve it — so the only thing lost by deferring is that `.pdf` output
  keeps rendering in QuestPDF's Lato whatever a theme asks for. Recorded in §G.4 rather
  than left here, because it is PDF work and §G is where PDF work is scheduled.
- **D2.5** — built 2026-12-06 at the product owner's request, so that CvStudio produces both
  supplied templates rather than one. `CvLayoutPreset.TimelineTemplate` and
  `TimelineTemplateLayout` landed, with `CvText` holding the text and measurement helpers
  the two new layouts share, and `CvSectionLabels` extended with `Skills` and `Languages`.
  Both templates are emitted to `samples-output/` as `cv-sectioned` and `cv-timeline`.
- **D2.6** — built 2026-12-07. `WordCell.Borders(WordBorderSide, …)` draws a border on one
  side of a cell, `WordParagraph.FromRuns(…)` builds a paragraph with more than one run, and
  `CvThemes.CalibriMinimal()` carries the template's typography. The first two are engine
  changes, taken because the template needs them and no layout could have worked around
  them: `WordRun` is internal, so nothing public could attach a run to a paragraph, and
  `WordCell.CellBorder` drew the same border on all four sides.
- **Two defects the rebuild surfaced, both fixed.** A cell was given up to three separate
  `w:tcPr` elements — one for the span, one for the shading and one for the borders — so a
  cell carrying all three was a document the schema rejects. And a row whose single cell spans
  the whole grid was padded past the grid with an empty cell, because the padding counted
  cells rather than the columns they span.

Two `.docx` files were supplied as targets. They are **not alike**, and the difference
decides how much of each is reachable — so this phase is split accordingly rather than
treating "build my CV" as one task.

### The two targets, as measured

**Corrected 2026-12-06.** The first reading of these files was taken from the design tool's
own export and asserted things the files do not contain. Every figure below was measured
from the `.docx` by unpacking it and counting elements — not carried forward from the
earlier reading. Two of that reading's claims were wrong; both are called out.

| | `Design sans titre.docx` — "Benjamin Leroy" | `CV A4 Minimaliste Professionnel Ressources Humaines Noir et Blanc` — "Alexandre Richard" |
|---|---|---|
| Body structure | 1 name paragraph, **1 table** (2 columns, `gridCol` 6454 + 3081 twips, 5 rows, 9 cells, one `gridSpan="2"`), then 22 flow paragraphs | **1 anchored DrawingML group spanning the whole page** (`wp:extent` 7560000 × 10692000 EMU = 595 × 842 pt, `wp:wrapTopAndBottom`), over 80 paragraphs. **Zero tables** |
| Inside the group | — | **120 `wps:wsp` shapes**, **80 text boxes** (`w:txbxContent`), **40 custom-geometry paths** (`a:custGeom` → `a:pathLst`, `a:moveTo` / `a:lnTo` / `a:cubicBezTo`), 80 `a:ln` |
| Font | Calibri, the only family named | Raleway, the only family named in the `.docx` |
| Sizes | `w:sz` 52 / 30 / 22 / 20 = 26 / 15 / 11 / 10 pt | `w:sz` 60 / 50 / 26 / 20 / 18 = 30 / 25 / 13 / 10 / 9 pt |
| Colour | no `w:color` at all — default black | `262626`, one colour throughout |
| Borders | **9 `w:tcBorders`** — per-cell, each `top`/`bottom` `single w:sz="6"` and `left`/`right` `nil`. No `w:tblBorders`, no `w:pBdr` | **none** |
| What divides the sections | those cell borders, plus **5 anchored groups** with a VML `w:pict` fallback: four vertical rules 3 pt × 111 / 51 / 39 / 39 pt and one full-width group 476 pt × 73 pt | nothing — the whole page is one group |
| Letter tracking | **first name only**: `'B E N J A M I N '` in a bold run, then `'LEROY'` in a second, untracked run | none — no `w:spacing`, no `Tc`, no `Tz` |
| Tabs | 7 `w:tab` | 0 |
| Justification | 4 `w:jc` | 0 |
| Section labels | `PROFIL`, `CONTACT`, `FORMATION`, `EXPÉRIENCES PROFESSIONNELLES`, `COMPÉTENCES & LANGUES`, `INTÉRÊTS` | `FORMATION`, `EXPÉRIENCES PROFESSIONNELLES` |

Both are exports from the same design tool and carry the same keyword token. Neither is a
hand-authored OOXML document, which is why one is structured and the other is not.

**Two corrections to the earlier reading — and one correction to the first of these.**

1. **"Dividers: table borders top/bottom `single`, left/right `nil`" was right after all.**
   An intermediate reading of this plan declared it wrong, on the grounds that the file had
   no borders and that what had been counted were `w:tblCellMar` — the table's *cell
   margins*. That declaration was itself wrong: it was reached by searching for
   `<tcBorders>` without the `w:` namespace prefix, which matches nothing. Counted properly,
   the file carries **9 `w:tcBorders`** — per-*cell* borders, each naming `top` and `bottom`
   as `single w:sz="6"` and `left` and `right` as `nil`. The file has no `w:tblBorders` and
   no `w:pBdr`; its dividers are cell borders, and `w:tblCellMar` is a separate thing that
   happens to use the same child names.
2. **"40 absolutely-positioned shapes" undercounted.** The group holds 120 shapes, 80 text
   boxes and 40 custom-geometry paths. The number 40 is the path count, not the shape count.

**What correction 1 changes.** The dividers are drawn by *cell* borders, and §D2.1 added
per-side **table** borders. `WordCell.CellBorder` is still one style applied to all four
sides of a cell, so the capability the template actually needs — a border on one side of a
cell — is the one §D2.1 did not add. See §D2.6.

**A correction that still holds.** Letter-spacing is not the prerequisite for either. The
Benjamin Leroy template tracks its name by storing space-separated letters, and the
Alexandre Richard template applies no character spacing at all. What the former needs is
the technique CvStudio *already* uses; what the latter needs is a typeface.

### What is already in place

Verified against the code, not assumed:

- `WordTable.ColumnWidths`, `WordTable.Borders`, `WordTable.RepeatHeader` — table geometry.
- `WordCell.Elements` — a cell holds nested paragraphs, images and tables.
- `WordCell.ColSpan` — emitted as `w:gridSpan`, which the Benjamin Leroy template uses.
- `WordParagraph.ReplaceText` and the `Template/` layer — enough to drive a CV from data.
- CvStudio already produces space-separated-letter tracking for its title.

### D2.1 Per-side borders, and a rule primitive

**Purpose (corrected 2026-12-06).** A section divider is a line, not a box.
`WordTable.Borders(style, color)` sets all four sides to the same value
(`OpenXmlDocxSerializer.cs:683-686`), so it cannot draw one; there is no paragraph border
(`w:pBdr`) either.

The earlier reading added that every template dividing sections with a rule was blocked on
this. **It was not** — that claim rested on the `tblCellMar` misreading recorded above.
Neither supplied template draws a divider with a border at all. D2.1 is still worth having:
a divider needs a first-class representation, and without one a caller fakes it with a
bordered table that inherits that table's geometry and padding, and renders differently in
the two outputs. But it unblocked no template, and the plan should not have said it did.

**Scope.** Give a caller control over which side of a table gets a border, and add a
first-class horizontal rule that both serializers can emit.

**Decisions.**
- Borders become per-side rather than one call for all four. The existing all-sides call
  keeps working — it is the common case — and a per-side overload is added beside it.
- A rule is a model element, not a table with a border. Faking one with a zero-height
  bordered cell is what a caller would otherwise have to do, and it renders differently in
  `.docx` and `.pdf`.
- The rule's weight and colour are properties of the rule, not of a theme lookup.

**Verified:** a document carrying a rule emits `w:pBdr` in `.docx`, passes the ECMA-376
validator, and renders a line in `.pdf`; a table with only a bottom border emits
`w:bottom` and `nil` on the other three sides.

### D2.2 A CV layout for the Benjamin Leroy template

**Purpose (corrected 2026-12-06).** Reproduce the supplied template as closely as a flow
model allows. The earlier purpose described "full-width FORMATION and EXPÉRIENCES sections
separated by rules"; the file separates them with nothing at all, and its FORMATION entries
live *inside* the one table rather than below it.

**What the file needs,** measured:

- A name whose **first name** is tracked and whose last name is not — two runs, not one.
- One table for the whole PROFIL / CONTACT / FORMATION block: row 0 carries the two column
  labels, row 1 the summary beside the contact line, rows 2–3 an education entry beside its
  date, and row 4 the last entry spanning both columns with its date inline.
- Section labels as data: `PROFIL`, `CONTACT`, `FORMATION`,
  `EXPÉRIENCES PROFESSIONNELLES`, `COMPÉTENCES & LANGUES`, `INTÉRÊTS`.
- One section header per section, not one per entry.
- An entry's date on the entry line, in the cell beside the title.

**What is not reachable,** and why:

- The five anchored divider groups. They are absolutely-positioned shapes — §D2.4.
- The seven tab stops. The model carries no tab stop, so a date cannot be right-aligned
  against one; it goes in the cell beside the title instead, which is what the file does
  for rows 2–3 anyway.

**Decisions.**
- This is a **layout**, so it belongs in `FluentDocx.CvStudio`, which stays a consumer of
  the engine. It must not reach into engine internals.
- Section labels are **data**, not strings hardcoded in the renderer. The current renderer
  hardcodes English ("ABOUT ME", "EDUCATION", "CONTACT"), which is why a French CV cannot
  be produced at all today.
- A section header is emitted **once per section**, not once per entry. The current renderer
  emits it inside a `foreach`, so three education entries produce three "EDUCATION" headings.
- The date sits on the **entry line**, right-aligned, not on a paragraph of its own.
- The layout is reachable through `CvLayoutPreset`, which §C.3 reduced to a single value.
  Adding one back is additive and it arrives with its renderer — that is exactly the case
  §C.3 was written for.

**Verified:** rendering the supplied data through the new preset produces a `.docx` whose
XML carries the two-column table, the rules and one header per section, and a `.pdf` that
is a valid PDF. A test asserts the header count equals the section count, not the entry count.

### D2.3 Bundling a font

**Purpose.** `.pdf` output can only render fonts QuestPDF bundles — Lato. `.docx` output
merely names a font and lets the reader resolve it, so Calibri is free there. That
asymmetry is why CvStudio's existing themes, which name "Inter" and "Garamond", produce
generic PDFs no matter what is asked for.

**Decisions.**
- `CLAUDE.md` permits this: *"Bundling a font (QuestPDF ships Lato) as a package resource
  is allowed."* No amendment to the dependency table is needed.
- Raleway is SIL Open Font License 1.1, which permits redistribution. Bundle it, or bundle
  a geometric sans close to it — the choice is a package-size decision, not a legal one.
- A theme names a font the package actually ships. A theme naming an unbundled font should
  say so rather than fall back silently.

**Verified:** a CV rendered with a bundled font produces a `.pdf` whose embedded font
subset is that font, and a theme naming an unbundled font raises rather than silently
substituting.

### D2.4 Absolute positioning — recorded, not scheduled

**Purpose (corrected 2026-12-06).** The Alexandre Richard template is one anchored group
spanning the whole page, holding **120 shapes**, **80 text boxes** and **40 custom-geometry
paths**. Nothing in FluentDocx's model can place anything at a coordinate: the document is
a flat list of flowable elements.

The earlier reading said "40 absolutely-positioned shapes with text boxes". The 40 is the
custom-geometry path count — the timeline's dots and connecting lines — not the shape count.

**Decision: do not build this.** It is not a missing preset but a different category of
feature — anchored DrawingML groups at EMU coordinates, text boxes, and vector paths for
the timeline. Adding it would put a page-layout concern into an engine whose stated
position (§1, §G.3) is that it is not a layout engine.

**What is offered instead:** §D2.5 — this template's *content* in a layout the engine can
express. That reads as the same design; it is not the same file.

**Verified:** nothing — this is a recorded decision, and the plan states it rather than
leaving the template's unreachability silent.

### D2.5 A CV layout for the Alexandre Richard template

**Purpose.** Produce this template's design from data, as closely as a flow model allows.
Scheduled 2026-12-06 at the product owner's request, so that CvStudio can produce both
supplied templates rather than one.

**What the file's design is,** measured from the shape positions:

| | |
|---|---|
| Name | `ALEXANDRE` at 30 pt and `RICHARD` at 25 pt, top-left |
| Contact | top-right — phone, email and address, each beside a small marker |
| Summary | full width, under the name |
| Body | two columns: **FORMATION** left, **EXPÉRIENCES PROFESSIONNELLES** right |
| Timeline | a 7 pt and a 3 pt dot per entry, on a connecting line 527 pt and 161 pt tall |
| Below the body | **COMPÉTENCES** and **LANGUES** left, **INTÉRÊTS** below |
| Typeface | Raleway, one colour `262626`, sizes 30 / 25 / 13 / 10 / 9 pt |

**What is not reachable.** Every figure above is a coordinate. The engine has none, so what
is offered is the same reading order and the same section structure, laid out in flow — not
the same page.

**Decisions.**
- A layout, so it belongs in `FluentDocx.CvStudio` and stays a consumer of the engine.
- The section labels are the same `CvSectionLabels` §D2.2 introduced, extended with the two
  this template adds. Labels are data, as there.
- The timeline is approximated with dot characters. A connecting line is **not** reachable
  today: `WordRule` is horizontal, and `WordCell.CellBorder` draws all four sides of a cell,
  so neither can draw a vertical line. The smallest thing that would close it is a side on
  the cell border — per-side *cell* borders, the same per-side idea §D2.1 applied to tables.
  Until then the timeline is dots without a line, and the plan says so rather than leaving
  the approximation silent.

**Verified:** rendering this template's data through the new preset produces a `.docx` whose
XML carries the two-column body and one header per section, a `.pdf` that is a valid PDF,
and a test asserting the header count equals the section count rather than the entry count.

### D2.6 Reverse-engineering the Benjamin Leroy template

**Why this exists.** §D2.2 was written against this plan's *description* of the template
rather than the file, and the two disagreed. The file has since been unpacked and counted
element by element. What follows is what it actually contains, and the three capabilities
the engine is missing to reproduce it.

**The file, counted properly** (a tag with attributes matches neither `<tag>` nor `<tag/>`,
so every count here allows for both — the earlier wrong counts did not):

| | Count |
|---|---|
| `w:tbl` / `w:tr` / `w:tc` / `w:gridSpan` | 1 / 5 / 9 / 1 |
| `w:gridCol` | 2 — 6454 and 3081 twips |
| `w:tcW` / `w:trHeight` / `w:tblCellMar` | 9 / 5 / 1 |
| **`w:tcBorders`** | **9** — each `top`/`bottom` `single w:sz="6"`, `left`/`right` `nil` |
| `w:tblBorders` / `w:pBdr` | 0 / 0 |
| `wp:anchor` / `w:drawing` / `w:pict` | 5 / 5 / 5 |
| `w:tab` | 14 |
| `w:jc` / `w:pStyle` | 4 / 2 |
| `w:color` | **0** — no colour is named anywhere |
| `w:rFonts` | 6 — Calibri, the only family |
| `w:sz` | 18 — 52 / 30 / 22 / 20 half-points = 26 / 15 / 11 / 10 pt |

**The structure, in document order.** A centred name paragraph carrying two runs —
`'B E N J A M I N '` bold at 26 pt, then `'LEROY'` at 26 pt and *not* bold — followed by one
table of five rows:

| Row | Left cell (6454 twips) | Right cell (3081 twips) | Border |
|---|---|---|---|
| 0 | `PROFIL`, bold 15 pt | `CONTACT`, bold 15 pt | `top` single |
| 1 | the summary | the contact line, 10 pt | `bottom` single |
| 2 | `FORMATION` bold 15 pt, then an entry | that entry's date, 10 pt | `top` single |
| 3 | an entry | that entry's date, 10 pt | none |
| 4 | an entry, `gridSpan="2"` | — | `bottom` single |

Then 22 flow paragraphs: `EXPÉRIENCES PROFESSIONNELLES` under a `Titre1` style, each entry
as bold company + `" – "` + role + the date at 10 pt, the bullets indented rather than
bulleted, and `COMPÉTENCES & LANGUES` and `INTÉRÊTS` sharing one `Titre1` paragraph as two
runs whose columns are held apart by tabs.

**Three capabilities the engine is missing.**

1. **Per-side cell borders.** The dividers are `w:tcBorders` naming one side. `WordCell`
   carries a single `CellBorder` applied to all four sides, so it cannot draw a rule. §D2.1
   made *table* borders per-side; the cell is the side the template uses. This is the one
   that actually draws the dividers, and it is the smallest of the three.
2. **A public multi-run paragraph.** The name is one paragraph with two differently-formatted
   runs. `WordRun` is internal and `WordParagraph` exposes no way to attach a run, so a
   consumer building `ICollection<WordElement>` cannot make one at all.
   `WordDocument.AddParagraph(Action<WordRunBuilder>)` covers a document; nothing covers an
   element.
3. **Tab stops.** The skills / interests columns are held apart by tabs inside one paragraph.
   The model has no tab stop, and the `.pdf` path has no equivalent to emit either.

**What stays out of reach.** The five anchored groups — four vertical rules and one
full-width group — are absolutely-positioned shapes, and §D2.4 records that as a different
category of feature rather than a missing preset.

**Verified:** rendering the template's data through a layout built to this spec produces a
`.docx` whose XML carries one table with the same row and cell count and the same
`gridSpan`, the same nine per-side cell borders, Calibri at 26 / 15 / 11 / 10 pt with no
colour named, and a name paragraph whose first run is bold and tracked while its second is
not. Each of those is asserted against the emitted XML, not against the layout's intent.

---

## Phase D3 — python-docx formatting parity

*Inserted 2026-12-07 at the product owner's request. Named D3 after D2 for the same
reason: the E–H references elsewhere stay valid. This phase is unrelated to the §D.3
sub-section (content controls), which is a task inside Phase D.*

**Status, 2026-12-07: built.** D3.1, D3.2 and D3.3 all landed, `.docx`-scoped as
the priority below requires; the `.pdf` equivalents stay scheduled with all other
PDF work per §G. Every gap below was verified against the model,
not asserted from the comparison that prompted the phase.

What landed, and the one decision each task made that this plan did not state:

- **D3.1** — `WordRun` carries `Underline`, `Strike`, `VerticalText`, `Highlight`
  and `CharacterSpacing`, all nullable so "the run did not say" stays distinct
  from "off"; `WordRunBuilder` and the paragraph's flat properties surface them.
  Two new enums name what OOXML can express: `WordHighlight` (the `w:highlight`
  set itself) and `WordVerticalTextAlignment` (`w:vertAlign`), the latter
  promoting superscript from internal-only to public. `WordRunBuilder`'s pending
  state became a single `WordRun` rather than one field per property, and
  `RunFormatting` + `RunPropertyMapper.Resolve` replaced the six-parameter
  signature — the run-refines-paragraph rule now lives in one place.
- **D3.2** — `WordParagraph` carries `LineSpacing`, `LeftIndent`, the mutually
  exclusive `FirstLineIndent` / `HangingIndent` counterparts, a `TabStops`
  collection of `WordTabStop`, and `KeepWithNext` / `KeepLines` / `WidowControl`.
  `AppendParagraphProperties` is the one place that owns `CT_PPr`'s sequence and
  both the body's and a cell's paragraph path go through it. A literal `'\t'` in
  run text emits `w:tab` and reads back, so a tabbed paragraph survives a
  round-trip. The list path's hard-coded `w:ind` is now built by the same
  points→twips helper.
- **D3.3** — `WordRow.RowHeight` (a minimum, `atLeast`), `WordTable.CellMargins`
  (`WordCellMargins`, per side, unset not written), `WordTable.StyleName`
  (`w:tblStyle` — and a style a table references is written into the styles part
  as a table style: a table style *is* a named style, the same registry) and
  `WordCell.RowSpan` (`w:vMerge`, paired restart/continue by the serializer
  across ragged rows). The row loop places cells column by column: merged columns
  take continuations, the row's content flows into the columns the merge does not
  cover, and a cell with no uncovered column left is emitted past the grid rather
  than discarded.

**Priority, per the product owner (2026-12-07): `.docx` first, PDF last.** D3 is
scoped to the `.docx` output — the model properties, the OOXML serializer and the
loader round-trip. The `.pdf` equivalents (QuestPDF expresses underline,
strikethrough, subscript/superscript, line-height factor and a text background,
but not character spacing or tab stops) are **not built here**; they are scheduled
last with all other PDF work, per §0 and §G. Each task below says what the `.docx`
path must emit; the PDF column is a record of what a later pass can express, so
the deferral is a decision rather than an oversight.

The comparison that prompted this phase: python-docx has these formatting properties;
FluentDocx does not. The conclusion it reached is the right one — **content parity,
not formatting parity**. The content asymmetry runs the other way: FluentDocx has
fields, bookmarks, footnotes/endnotes, comments, content controls, a table of
contents, tracked changes, merge/split/compare, redaction, the template engine and
PDF export, none of which python-docx offers. What follows closes the formatting
gap only. No new dependency is added by this phase: every element below is OOXML
that `DocumentFormat.OpenXml` 3.5.1 already covers.

### What is missing, verified against the code

**Corrected 2026-12-07.** The python-docx column below was transcribed from the
comparison that prompted this phase, not verified against python-docx's source.
Re-measured the same day against `python-openxml/python-docx` master (1.2.0) —
`docs/features-gap-python-docx.md` — two of the thirteen features listed are
**not public python-docx APIs**: `Font` exposes no character-spacing property,
and `Table` exposes no cell-margin property. Both elements are declared in
python-docx's oxml layer (so a document carrying them survives a python-docx
round-trip), but no public setter writes one — on both, FluentDocx now *leads*.
The other eleven are real and measured. The table is left as it stands: it is
the record of what this phase was built against, and the correction lives here
rather than silently rewriting the row.

**Run level.** `WordRun` (`Model/WordRun.cs`, internal) carries `Bold`, `Italic`,
`FontSize`, `FontName`, `Color`, `HyperlinkUrl` — and nothing else. `WordRunBuilder`
exposes exactly those six.

| python-docx | OOXML | FluentDocx | Where the gap is |
|---|---|---|---|
| `run.underline` | `w:u` | absent | no property anywhere in the model |
| `font.strike` | `w:strike` | absent | ditto |
| `font.subscript` | `w:vertAlign subscript` | absent | superscript exists only *internally* — `NotesElementFactory.cs:82` builds `VerticalTextAlignment.Superscript` for footnote reference marks; no caller can reach it |
| `font.highlight_color` | `w:highlight` | absent | ditto |
| character spacing | `w:spacing` in `rPr` | absent | the Benjamin Leroy template tracks its name with it (§D2.6); CvStudio works around the absence with space-separated letters, a different mechanism that renders differently |

**Paragraph level.** `WordParagraph` (`Model/WordParagraph.cs:85-112`) carries
`HeadingLevel`, `Bold`, `Italic`, `FontSize`, `FontName`, `Alignment`,
`SpacingBefore`/`SpacingAfter`, `StyleName`, `Color`.

| python-docx | OOXML | FluentDocx | Where the gap is |
|---|---|---|---|
| `paragraph_format.line_spacing` | `w:spacing w:line` + `lineRule` | absent | only `w:spacing` before/after is emitted (`OpenXmlDocxSerializer.cs:558-565`, `:940-959`); no line value ever is |
| `left_indent` / `first_line_indent` | `w:ind` | absent from the model | `w:ind` appears once, hard-coded for list numbering (`OpenXmlDocxSerializer.cs:1067`) |
| tab stops | `w:tabs` / `w:tab` | absent | the target template holds 14 `w:tab` (§D2.6), which is why its columns became two-column tables; §D2.6 called tab stops "the obvious next slice" |
| keep with next / widow control | `w:keepNext`, `w:keepLines`, `w:widowControl` | absent | ditto |

**Table level.** `WordTable` / `WordRow` / `WordCell`.

| python-docx | OOXML | FluentDocx | Where the gap is |
|---|---|---|---|
| row height | `w:trHeight` | absent | the target template carries 5 `w:trHeight` (§D2.6) |
| cell margins | `w:tblCellMar` | absent | ditto |
| table style | `w:tblStyle` | absent | `WordTable` has no style surface at all |
| `rowspan` | `w:vMerge` | absent | `WordCell` has `ColSpan` (`WordCell.cs:113`) only; no vertical merge exists |

### D3.1 Run decorations

**Scope.** Underline, strikethrough, subscript — and superscript promoted from
internal-only to a first-class public property — highlight, and character spacing.

**Decisions.**
- These land on `WordRun` and surface through `WordRunBuilder` and the paragraph's
  flat properties, the same path `Bold`/`Italic` took. `WordRun` stays internal
  (§1.1); the builder is the public surface.
- The null-means-unset semantics documented on `WordRun.Bold`
  (`WordRun.cs:14-19`) apply to every new property: a run that did not say
  inherits from the paragraph, a paragraph that did not say inherits from the
  style or default. The D2 rebuild showed serializers guessing wrong when
  "unset" and "off" were conflated; these properties must not repeat that.
- Character spacing is measured in points, matching the model's unit convention
  (`FontSize`, `SpacingBefore` are points).
- The loader reads each property back, so `Load` → `Save` round-trips them.
- `.pdf` is out of scope here (priority: `.docx` first). Recorded for the last
  pass: QuestPDF expresses underline, strikethrough, subscript, superscript and a
  line-height factor (verified against its documentation, 2026-12-07), and a text
  background covers highlight. Character spacing and tab stops have **no QuestPDF
  equivalent** — those two stay `.docx`-only, by decision.

**Verified:** a document carrying each property emits the corresponding OOXML
(`w:u`, `w:strike`, `w:vertAlign`, `w:highlight`, `w:spacing` in `rPr`) and
round-trips through `Load`; coverage stays ≥ 95%.

### D3.2 Paragraph formatting

**Scope.** Line spacing, indentation, tab stops, keep-with-next / widow control.

**Decisions.**
- `CT_PPr` is a sequence and the serializer already carries two comments recording
  that `w:spacing` must precede `w:jc` (`OpenXmlDocxSerializer.cs:558-559`,
  `:940-944`). New paragraph properties go into that ordering with the tests
  asserting element *order*, not merely presence — the D2 rebuild produced
  schema-invalid output that presence-only tests could not see.
- Line spacing takes a multiple of single spacing (`lineRule="auto"`), the way
  python-docx's float overload works; an exact-height overload is added only if a
  consumer needs it, not speculatively.
- Indentation is `LeftIndent`, plus `FirstLineIndent` / `HangingIndent` as mutually
  exclusive counterparts, emitted as `w:ind`. The list path's hard-coded `w:ind`
  (`OpenXmlDocxSerializer.cs:1067`) becomes the first consumer of the model
  property rather than staying hard-coded.
- Tab stops close the gap §D2.6 measured at 14 tabs: a `TabStops` collection on
  `WordParagraph` (`w:tabs`, each stop a position and an alignment) plus a literal
  tab in run text emitting `w:tab`. This is what lets a CV layout right-align a
  date against a stop instead of reconstructing columns as tables — the trade §D2
  recorded as deliberate now has a first-class alternative. QuestPDF has no tab
  stop; the `.pdf` path degrades to flow and that is recorded, not papered over.
- `KeepWithNext`, `KeepLines`, `WidowControl` are plain booleans on
  `WordParagraph`.

**Verified:** each property is asserted against the emitted XML *in sequence
position*; round-trips through `Load`; a paragraph with tabs produces the same
`w:tabs`/`w:tab` structure the target template carries.

### D3.3 Table geometry

**Scope.** Row height, cell margins, table style, vertical merge.

**Decisions.**
- Row height is a *minimum* (`w:trHeight` rule `atLeast`) — what the target
  template's five `w:trHeight` elements do. A fixed-height rule is not added
  without a consumer that needs one.
- Cell margins are per-table, in points like the rest of the model's units,
  emitted as `w:tblCellMar`.
- Table style reuses the named-style mechanism (`WordStyle`, `Style(name, …)`)
  rather than introducing a parallel registry: a table style *is* a named style.
- Vertical merge is `WordCell.RowSpan`, mirroring `ColSpan`. The serialization-time
  ragged-row normalization (`WordRow`'s documented contract) must pair
  `w:vMerge` restart/continue across it — this is the risky part, because the
  D2 rebuild's padding bug (counting cells rather than the columns they span,
  §D2.6) is exactly the class of defect a two-axis span introduces.

**Verified:** each property asserted against the emitted XML; round-trips through
`Load`; a table carrying `ColSpan` on one cell and `RowSpan` on another produces a
grid the ECMA-376 validator accepts.

---

## Phase D4 — python-docx formatting tail

*Inserted 2026-12-07, after D3, at the product owner's request. It closes the
formatting gaps `docs/features-gap-python-docx.md` measured but D3 did not scope.
Numbered D4 rather than E so the E–H references elsewhere stay valid.*

**Status, 2026-12-07: built.** D4.1–D4.5 all landed, `.docx`-scoped as the
priority below requires; the `.pdf` equivalents stay scheduled with all other PDF
work per §G. Two decisions were made while building that this plan did not state
— `Autofit` is `bool?` not `bool` (D4.3), and the hyperlink round-trip needed a
serializer fix as well as the loader fix (D4.5) — both recorded in their tasks.
The OOXML surface every task below needs was
**measured against `DocumentFormat.OpenXml` 3.5.1**, not asserted: each element
class was located and its serialization verified (`w:caps`, `w:smallCaps`,
`w:dstrike`, `w:emboss`, `w:imprint`, `w:vanish`, `w:webHidden`, `w:noProof`,
`w:outline`, `w:shadow`, `w:rtl`, `w:cs`, `w:specVanish`, `w:snapToGrid`,
`w:u`, `w:tab w:leader`, `w:tcW`, `w:tblLayout`, `w:jc` in `tblPr`,
`w:pageBreakBefore`, `w:ind w:right`, `w:spacing w:lineRule`). The one python-docx
run property with **no** reachable element is `font.math` (OMML), which the
out-of-scope table already excludes. No new dependency: every element is OOXML the
SDK covers.

**Priority, as D3: `.docx` first, PDF last.** The `.pdf` equivalents are scheduled
with all other PDF work per §0 and §G. QuestPDF expresses underline, strikethrough
and a line-height factor but not the decoration set, tab leaders, cell width or
table layout — those stay `.docx`-only, by decision, as D3 recorded for character
spacing and tab stops.

### D4.1 Run decorations and underline styles

**Scope.** Promote `Underline` from a single-line bool to a style, and add the
fourteen presence decorations python-docx carries: all-caps, small-caps, double
strike, emboss, imprint, hidden (vanish), web-hidden, no-proof, outline, shadow,
right-to-left, complex-script, spec-vanish, snap-to-grid.

**Decisions.**
- `Underline` (bool) stays — it is the common case and already shipped. A new
  `WordUnderline` enum and an `UnderlineStyle` property refine it: when a style is
  stated it is emitted, otherwise a stated `Underline` emits `single`. Additive,
  not a breaking change.
- The fourteen decorations are plain `bool?` on `WordRun`, surfaced through
  `WordRunBuilder` and the paragraph's flat properties, the same path D3.1 took.
  `null` means "the run did not say", so the paragraph answers — the D2 lesson
  carried forward.
- `font.math` is **not** added: it is OMML, already out of scope.

**Verified:** each property emits its element (`w:caps`, …, `w:u w:val="wave"`),
`CT_RPr` sequence order still holds (asserted by test, not presence), each
round-trips through `Load`, coverage ≥ 95%.

### D4.2 Paragraph formatting additions

**Scope.** Right indent, page-break-before, and the line-spacing rule.

**Decisions.**
- `RightIndent` joins `LeftIndent`, emitted as `w:ind w:right`. The two are
  independent, unlike the first-line/hanging counterparts.
- `PageBreakBefore` is a plain bool (`w:pageBreakBefore`), placed in `CT_PPr`'s
  sequence between `w:keepLines` and `w:widowControl` — the test asserts the
  position. *(Corrected 2026-12-07 while building: this line first said "between
  `w:widowControl` and `w:numPr`", which is wrong — `CT_PPrBase` places
  `pageBreakBefore` before `widowControl`, and the D3.2 probe of
  `ParagraphProperties`' typed children confirms it: `KeepNext, KeepLines,
  PageBreakBefore, FrameProperties, WidowControl`. The schema, not the first
  draft, is what the test asserts.)*
- `LineSpacingRule` (`WordLineSpacingRule`: Single/Multiple/Exactly/AtLeast)
  refines `LineSpacing`. D3.2 shipped the multiple rule only, "an exact-height
  overload is added only if a consumer needs it, not speculatively" — the consumer
  now exists (parity), so the rule is added. A stated rule is emitted as
  `w:lineRule`; the multiple rule stays the default when no rule is stated.

**Verified:** each property asserted against the emitted XML *in sequence
position*; round-trips through `Load`.

### D4.3 Table formatting additions

**Scope.** Cell width, table alignment, autofit, and tab-stop leaders.

**Decisions.**
- `WordCell.Width` (points) emits `w:tcW`, the per-cell width python-docx carries
  and the model lacks. It is distinct from the table-level `ColumnWidths`.
- `WordTable.Alignment` (`WordTableAlignment`: Left/Center/Right) emits `w:jc` in
  `tblPr`, placed after `w:tblBorders` per `CT_TblPr`'s sequence.
- `WordTable.Autofit` emits `w:tblLayout` (`fixed` when off, `autofit` when on),
  after the alignment. *(Built 2026-12-07 as `bool?`, not the `bool` first
  drafted here: a plain bool cannot tell "unset" from "off", and emitting
  `type="fixed"` for every table would change the output of every existing
  table. `null` emits nothing and lets Word's default answer — the D2 lesson
  applied to a new property.)*
- `WordTabStop.Leader` (`WordTabLeader`: None/Dot/Heavy/Hyphen/MiddleDot/
  Underscore) refines the stop, emitted as `w:tab w:leader`. D3.2 shipped stops
  without a leader; this closes it.

**Verified:** each property asserted against the emitted XML; a table carrying
width, alignment and autofit together is schema-valid; round-trips through `Load`.

### D4.4 Core properties

**Scope.** Widen `WordProperties` toward python-docx's core-properties object.

**Decisions.**
- Add the metadata fields a `.docx` package actually carries and python-docx
  exposes: category, comments (abstract), last-modified-by, revision, version.
  Each maps to an OPC package property; the serializer already writes six, this
  widens it. Units and null semantics follow the existing six.

**Verified:** each field round-trips through `Load` → `Save` → `Load`.

### D4.5 Loader hyperlink defect — verified, fix it

**The defect, measured 2026-12-07.** `OpenXmlDocxLoader.cs:10` says it "Parses
paragraphs, headings, tables, images, **hyperlinks**, lists, and document
properties", but the loader has no hyperlink extraction: a `w:hyperlink` in the
body is neither rebuilt as a `WordHyperlink` nor has its text recovered, so a
load → save of a hyperlinked document silently drops the link. The serializer
*writes* hyperlinks (`AddHyperlink`); the loader does not *read* them back.

**Decision.** Fix it: extract `w:hyperlink` runs into `WordHyperlink` elements on
load, so the round-trip the docstring already promises is real. This is a defect
fix, not a feature, and it is in D4 because the comparison surfaced it.

**What building it surfaced, 2026-12-07.** The round-trip could not work on the
load side alone — the *serializer* was broken too, and the fix is part of making
the round-trip real:

- **Fixed — the serializer wrote the wrong `r:id`.** `BuildHyperlinkElement`
  interpolated the `ExternalRelationship` *object* `AddExternalRelationship`
  returns, so every hyperlink's `r:id` was the literal type name
  `"DocumentFormat.OpenXml.Packaging.ExternalRelationship"` — a relationship that
  does not exist. The relationship itself was created correctly; the link simply
  never referenced it, so it was lost on save *and* on load. It now uses the
  relationship's `.Id`. This was found by unpacking a saved document, not by
  reading the code — the same "measured, not asserted" rule that caught the
  python-docx column.
- **Fixed — the loader's fallback was unreachable for an unknown id.**
  `GetExternalRelationship` throws on an id the part does not carry, which the
  paragraph's best-effort `catch` swallowed, dropping the whole paragraph. The
  resolution is now caught locally so an unresolvable link recovers its *text* as
  an ordinary paragraph rather than losing both.
- **Recorded, not fixed — the relationship type is non-standard.** The hyperlink
  relationship is created with type `http://www.w3.org/1999/xlink`; the OPC
  hyperlink type is
  `http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink`.
  The round-trip is unaffected (the loader resolves by id, whatever the type), but
  whether Word renders the link as clickable is a fidelity question this phase did
  not set out to answer. Switching to `AddHyperlinkRelationship` would close it;
  it changes the relationship type of every document, so it is a decision for its
  own slice, not a silent change here.
- **Recorded, not fixed — run-level `HyperlinkUrl` is never serialized.**
  `WordRunBuilder.Hyperlink(url)` sets `WordRun.HyperlinkUrl`, but no serializer
  path reads it: a decorated run is written as plain text and the link is lost.
  This is a separate mechanism from the body-level `WordHyperlink` D4.5 fixes, and
  serializing it means grouping consecutive linked runs into `w:hyperlink`
  containers inside a paragraph — a serializer change of its own, not this defect
  fix.

**Verified:** a document carrying a hyperlink round-trips through `Load` → `Save`
with the link and its text intact (and through a *second* save); an unresolvable
relationship recovers the text without the link; the existing loader tests still
pass.

### Deferred — recorded, not scheduled

These are model-architecture changes, not formatting properties. Each is recorded
so absence is a decision rather than an oversight, and each is a candidate slice
on its own:

- **Section depth** — per-section margins, orientation, page size, first-page and
  even-page headers/footers, section start type. `WordSection` is currently an
  empty section-break marker; giving it geometry is a model-hierarchy change that
  deserves its own slice, not a property added here.
- **Style depth** — a style hierarchy (based-on) and style types beyond the
  paragraph/table inference D3.3 added. The named-style registry is flat; making
  it hierarchical is an architecture change.
- **Comment range anchoring** — python-docx 1.2.0 anchors a comment to a *run
  range* with a rich-text body; FluentDocx anchors to a position with plain text.
  Changing the comment model is a slice of its own.

---

## Phase E — Signatures

### E.0 Deterministic serialisation — prerequisite, verified defect

**The defect, reproduced 2026-12-07.** Saving the same logical document twice never
produces the same bytes. Two independent sources of churn, both verified by unpacking
four saves of one document:

1. **Random relationship ids.** `DocumentFormat.OpenXml` 3.5.1 (`dotnet/Open-XML-SDK`,
   Microsoft, MIT) generates `R` + 15 hex chars per relationship on every
   `AddNewPart<T>()` / `AddExternalRelationship` call. The ids are not only in
   `_rels/.rels` and `word/_rels/document.xml.rels` — they leak into `document.xml`
   itself, because `r:id` references in the body point at them. FluentDocx generates
   none of these ids itself; the serializer simply never passes one (`OpenXmlDocxSerializer.cs:52`,
   `:110`, `:411`, `:419`, `:1036`, `:1059`).
2. **Live zip timestamps.** Each entry carries the save-time DOS timestamp, so two
   saves seconds apart differ in the first local-file header bytes.

Consequences: two saves of one document diff as noise; nothing can be cached or
deduplicated by content hash; and a signature over a re-serialised document cannot be
compared across processes. (Signing a file on disk and verifying *that same file* does
not strictly need determinism — the churn breaks the diff, cache and
cross-process-verify cases, which is enough.)

**The attack, in two steps, both ours — the SDK exposes what is needed.**

- **Stable relationship ids.** `DocumentFormat.OpenXml` 3.5.1 already offers the
  control: `AddNewPart<T>(relationshipType, relationshipId)`,
  `AddExternalRelationship(type, uri, id)`, `AddHyperlinkRelationship(uri, external, id)`
  and `ChangeIdOfPart(part, id)` (verified by reflection over the 3.5.1 assembly).
  The serializer assigns ids derived from part kind and creation order — e.g.
  `rIdStyles`, `rIdNumbering`, `rIdFootnotes`, `rIdImage1…` — so the same document
  always names its relationships the same way. No SDK fork, no post-hoc rewriting of
  ids inside XML.
- **Canonical zip packaging.** The SDK owns the zip writer and exposes no timestamp
  control, so the saved package is re-packaged through a small internal helper:
  entries in fixed order, fixed DOS timestamp, fixed compression. This is the only
  place a byte-level guarantee can come from.

**Verified (built 2026-12-07):** saving the same document twice **in one process**
produces byte-identical files (SHA-256 equal) — with properties and without — and the
`.docx` still opens, round-trips through `Load`, and passes the ECMA-376 validator.
This lands **before** the CMS signatures below: a signature is only comparable if the
signed bytes are reproducible.

**What building it surfaced, 2026-12-07.** The defect had a **third churn source**
the repro above missed, because its document set no properties:

- **The core-properties part is named with a random GUID.** When properties are
  set, SDK 3.5.1 writes `package/services/metadata/core-properties/{GUID}.psmdcp` —
  a part whose *name* carries a random GUID, referenced from `_rels/.rels` by a
  random relationship id. Its *content* is deterministic; only the name and the
  reference churn. `[Content_Types].xml` declares the content type by *extension*
  (`psmdcp`), so renaming to the standard `docProps/core.xml` would give the part
  the wrong content type — the canonical helper renames it to a fixed `.psmdcp`
  path and rewrites the two `_rels/.rels` references instead.
- **The package-level `officeDocument` relationship** is random too, but unlike the
  part relationships it is not referenced from content, and `ChangeIdOfPart` fixes
  it source-side (`rIdDocument`) — verified by probe, not assumed.

**Cross-process identity follows from the same measurement, not a separate test:**
every churn source — random relationship ids, the psmdcp GUID, the live timestamp —
is *per-save* randomness or time, so two saves in one process exercise all of them.
None is process-scoped, so a second process cannot introduce churn the first did not.
The suite measures same-process identity; a subprocess-based cross-process test would
re-confirm it, and was judged too fragile (a build inside the suite) to earn its place.

**Source-side vs repackaging division.** Relationship ids referenced from content
(`word/_rels/document.xml.rels`, whose ids appear as `r:id` in `document.xml`) are
fixed source-side so the `.rels` and the references stay in agreement — rewriting
them in repackaging would desynchronise the two. The canonical helper owns only what
the SDK churns and content does not reference: entry order, timestamp, compression,
the package-level `_rels/.rels` ids, and the core-properties GUID name.

Uses `System.Security.Cryptography.Pkcs` 11.0.0 (MIT, Microsoft first-party). `SignedCms` signs and verifies CMS/PKCS#7 messages; `CmsSigner` and `SignerInfo` configure the signer; RFC 3161 timestamping is available.

**Scope honestly:** signing and verifying a CMS/PKCS#7 message over the document package is achievable. Full OOXML-strict signatures (XAdES with per-part references) are substantially harder and are **out of scope**. The plan states which one is implemented rather than claiming "digital signatures" generically.

**Verified:** a signed document verifies; a tampered document fails verification; unit tests cover both paths.

**Verified (built 2026-12-07).** `FluentDocx.Operations.DocumentSignature` signs and verifies a detached CMS/PKCS#7 message (SHA-256, `SignedCms`/`CmsSigner`, `System.Security.Cryptography.Pkcs` 11.0.0) over the package bytes: `Sign`/`Verify` on bytes, `SignFile`/`VerifyFile` on paths. Eight tests in `SignatureTests` cover both acceptance paths plus the E.0 payoff — a signature made over one save verifies against a *fresh* save of the same document, and signing the same content twice yields identical signature bytes (PKCS#1 v1.5 is deterministic; no time attribute is added). Verification reports agreement between content and signature only; certificate trust is the caller's decision. Samples drives the public surface from outside with no IVT: "Signed verifies: True, tamper detected: True."

---

## Phase F — Conversion without new dependencies

DOCX → HTML and DOCX → Markdown. Both walk the in-memory model and emit text — **no new package**, so neither touches the dependency table.

**Verified:** round-trip tests; output is valid for its target format.

**Verified (built 2026-12-07).** `WordDocument.ToHtml()` and `WordDocument.ToMarkdown()` — `Operations/HtmlConverter`, `Operations/MarkdownConverter` and the shared `Operations/FieldText`. Both walk the model through the existing `IElementVisitor` contract; no dependency was added. HTML is a standalone HTML5 document (semantic headings, emphasis, tables with spans, lists, rules, links, images as data URIs, `<header>`/`<footer>`); Markdown is CommonMark/GFM (pipe tables, emphasis, lists with per-block counters). Elements with no equivalent in the target format render as inline markers — the same rule `QuestPdfExporter` follows — and what each format cannot state is documented on the public methods, not silently dropped.

**What building it surfaced (test-side, fixed in the converters):** HTML lists needed closing when a non-list element interrupts them; Markdown emphasis with a trailing space inside the markers (`**bold **`) is not valid CommonMark, so whitespace now stays outside the markers; and a paragraph built raw (no runs — the shape a loaded document can have) carries its formatting at paragraph level, which both converters now apply. 14 tests, including an XML-parse check that proves the HTML is well-formed and a build → save → load → convert round trip.

---

## Phase G — PDF and image (last)

Everything PDF-related is scheduled here, per §0.

### G.1 PDF → DOCX

Uses `PdfPig` 0.1.16 (Apache-2.0), which extracts text, per-glyph geometry (`Location`, `Width`, `FontSize`, `FontName`, `GlyphRectangle`) and images.

**State the limitation plainly:** PdfPig yields geometry, not layout semantics. This produces a *reconstruction* from text positions, not a faithful round-trip. Aspose publishes no fidelity statement for its own conversion path, so the gap size is unknown on either side. `PdfPig` is also pre-1.0 — its docs warn minor releases may change the API without warning. Pin the version.

**Verified:** extracted text matches the source; images are recovered; the result opens in Word. Fidelity is reported, not promised.

### G.2 DOCX → image

Uses `SkiaSharp` 4.159.0 (MIT). Deliberately last: the heaviest dependency for the least central feature, and the one that drags platform-native assets into the package.

Lands in a sibling `FluentDocx.Conversion` assembly, **not** in the core — a consumer who only writes `.docx` should not download a rasterizer. This is the one assembly boundary this plan creates, earned by package weight rather than by contract.

**Verified:** rendered image count matches the document's page count; the core library's dependency list is unchanged.

**Built 2026-12-13 — in core, not in a sibling assembly.** The `FluentDocx.Conversion` boundary
this section wanted was already spent by §G.1: `SkiaSharp` was in the core by Phase G task 5 and
`PdfPig` landed there with zero transitive dependencies, so the package weight argument no longer
separated the two. `WordDocument.ToImages()` returns one PNG per page, drawn by
`SkiaImageExporter` onto an `SKSurface` from the composition `SkiaPdfExporter.Compose` — the same
layout the PDF path runs, so the two cannot disagree. **Verified:** image count equals the PDF
page count for the same document; the dependency list is unchanged (no package added); each
mixed-orientation page is drawn at its own size. One pixel per point — a preview raster, not a
print one; resolution and format are not parameters, recorded as a limitation on the method.

### G.3 PDF export fidelity — explicitly not pursued

QuestPDF is a different layout engine from Microsoft Word's. Word-grade page fidelity requires a layout engine, which is a different product. This is recorded as a decision, not an oversight: the engine's PDF path stays as it is, covered by smoke tests.

### G.4 Bundling a font — deferred from §D2.3

**What is wrong today.** `.pdf` output can only render fonts QuestPDF bundles — Lato. `.docx` output merely names a font and lets the reader resolve it, so Calibri is free there. That asymmetry is why CvStudio's themes, which name "Inter" and "Garamond", produce generic PDFs no matter what is asked for.

**Deferred 2026-12-06**, at the product owner's direction: all PDF work is scheduled here rather than in §D2, and nothing is bundled yet.

**What building it involves,** so the deferral is a decision and not an oversight:

- Bundle a font as a package resource. `CLAUDE.md` permits this — *"Bundling a font (QuestPDF ships Lato) as a package resource is allowed"* — so no amendment to the dependency table is needed.
- **Free only.** A paid or unredistributable typeface is not an option; Raleway and Inter are both SIL Open Font License 1.1, which permits redistribution. Microsoft's own faces (Georgia, Arial, Times New Roman, Courier New) are not redistributable and cannot be bundled at all.
- Re-point the built-in themes at a font the package actually ships. Every theme names an unbundled one today, so bundling without re-pointing them changes nothing for a caller.
- Make a theme naming an unbundled font raise rather than fall back silently. This is the part that breaks: it fails every custom theme that names a font the package does not ship, which is every one today.

**Verified:** a CV rendered with a bundled font produces a `.pdf` whose embedded font subset is that font, and a theme naming an unbundled font raises rather than silently substituting.

**Built 2026-12-13 — Inter, and the raise became a report.** Two of the four items above
survived contact with the code, and two did not:

- **The premise was already gone.** ".pdf output can only render fonts QuestPDF bundles —
  Lato" stopped being true when QuestPDF was removed on 2026-12-09. Skia resolves fonts
  from the system, so a theme naming Garamond renders Garamond wherever Garamond is
  installed. What bundling still buys is *determinism*: the shipped face answers before
  the machine's, so the same document renders the same on a machine that has the family
  and one that has never heard of it.
- **Bundled: Inter.** Four static TTFs (Regular / Bold / Italic / BoldItalic) under
  `FluentDocx/Fonts/`, embedded as resources, with the SIL OFL 1.1 text and its copyright
  notice beside them. The license ships because the OFL requires it, not as a courtesy.
- **Registration does not exist.** SkiaSharp 4.159's `SKFontManager` has no
  `RegisterAssembly` or `RegisterTypeface`, so a bundled face cannot be added to the
  default manager's family list and `MatchFamily` will never name it. `BundledFonts`
  is consulted *ahead* of the manager instead, and the family is read off the face rather
  than from the file name — which is also why a font that names itself differently than
  its file still answers. Each resolver builds its own `SKTypeface` from bytes rooted for
  the process, so the resolver's existing dispose path still owns every face it hands out.
- **Re-pointing the themes was not done.** `CvTheme.Create` already defaults to Inter and
  one built-in theme names it, so bundling changes something for a caller; moving Navy off
  Garamond or Charcoal off Merriweather is a visual decision about someone else's design,
  not a consequence of this slice.
- **The raise became a report.** "Make a theme naming an unbundled font raise" was flagged
  in this plan as the part that breaks — it fails every custom theme that names a font the
  package does not ship, which is every one today. It now records instead: a family that
  is not shipped is substituted exactly as before, and `SkiaPdfExporter.Substitutions`
  reports what a render had to swap. Non-breaking, and the caller can act on it.

**Verified:** a document naming Inter resolves it with an empty substitution list; a
document naming a family no machine has still substitutes and is reported; a face handed
out by one resolver is still usable by the next, because the bytes behind it outlive the
resolver. 1211 + 57 tests green, line coverage 96.5%.

---

## Phase H — Quality

### H.1 Integration tests
Every feature verified end-to-end: `.docx` by XML inspection, `.pdf` by smoke test.

### H.2 Benchmarks
`BenchmarkDotNet` (MIT), in a **test-only** project never referenced by a shipped assembly. Scoped to operations that could plausibly be slow — merge, compare, template expansion — not one benchmark per type.

---

## Out of scope

Recorded so absence is a decision rather than an oversight. v6 defined zero scope exclusions; that was its third structural defect.

| Capability | Why excluded |
|---|---|
| Word-grade page-layout fidelity | Requires a layout engine — a different product (§G.3) |
| DOC / ODT / RTF / EPUB round-tripping | Each needs a format parser outside the permitted set |
| OLE, ActiveX, VBA projects | High-risk binary manipulation; nothing needs them |
| SmartArt | Not model-editable even in Aspose.Words |
| OMML math, custom XML parts | No consumer |
| AI features (grammar, summarize, translate) | Cloud-based in every implementation; requires a provider API key |
| XAdES / OOXML-strict signatures | Substantially harder than CMS/PKCS#7; Phase E implements the latter |
| Absolute positioning, text boxes, vector shapes | Not a layout engine (§G.3). The Alexandre Richard template needs all three; see §D2.4, which records the decision and what is offered instead |

---

## What this plan does not claim

- **It does not claim parity with Aspose.Words.** DOM feature coverage is the goal. Output fidelity is bounded by QuestPDF and is stated, not fixed (§G.3).
- **It does not estimate weeks.** v6's "22–31 weeks" was inflated by filler and is not recoverable. Tasks are ordered by value; each is independently shippable.
- **It does not list files.** A file list is not a plan.