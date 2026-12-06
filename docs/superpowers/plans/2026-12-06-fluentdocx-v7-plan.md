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

Two `.docx` files were supplied as targets. They are **not alike**, and the difference
decides how much of each is reachable — so this phase is split accordingly rather than
treating "build my CV" as one task.

### The two targets, as parsed

| | `Design sans titre.docx` — "Benjamin Leroy" | `CV A4 Minimaliste Professionnel Ressources Humaines Noir et Blanc` — `.docx` + `.pdf`, "Alexandre Richard" |
|---|---|---|
| Body structure | 1 name paragraph, **1 table** (2 columns, 5 rows, one `gridSpan="2"` cell), then 22 flow paragraphs | **1 paragraph holding 1 anchored DrawingML group with 40 absolutely-positioned shapes**, each carrying its own text box. **Zero tables** |
| Font | Calibri | Raleway, **two weights** (the PDF embeds two subsets) |
| Sizes | 26 / 15 / 11 / 10 pt | 30 / 25 / 13 / 10 / 9 pt |
| Colour | none specified — default black | `262626`, one colour throughout |
| Dividers | table borders: top/bottom `single`, left/right `nil` | none |
| Letter tracking | **space-separated letters** in one bold run — `'B E N J A M I N  LEROY'` | none applied — no `w:spacing w:val`, no `Tc`, no `Tz` |
| Distinctive feature | full-width sections between two-column rows | a **timeline**: dots and connecting lines drawn as vector paths |

Both are authored by the product owner and carry the same keyword token, so both are
exports from the same design tool. Neither is a hand-authored OOXML document, which is
why one is structured and the other is not.

**A correction worth recording.** An earlier reading of this work held that letter-spacing
was the prerequisite for both. It is not: the Benjamin Leroy template achieves its tracking
by storing space-separated letters in a single run, and the Alexandre Richard template
applies no character spacing at all. What the former needs is the technique CvStudio
*already* uses (`ReferenceTemplateLayout` joins the title's characters with spaces); what
the latter needs is a typeface.

### What is already in place

Verified against the code, not assumed:

- `WordTable.ColumnWidths`, `WordTable.Borders`, `WordTable.RepeatHeader` — table geometry.
- `WordCell.Elements` — a cell holds nested paragraphs, images and tables.
- `WordCell.ColSpan` — emitted as `w:gridSpan`, which the Benjamin Leroy template uses.
- `WordParagraph.ReplaceText` and the `Template/` layer — enough to drive a CV from data.
- CvStudio already produces space-separated-letter tracking for its title.

### D2.1 Per-side borders, and a rule primitive

**Purpose.** A section divider is a line, not a box. `WordTable.Borders(style, color)` sets
all four sides to the same value (`OpenXmlDocxSerializer.cs:683-686`), so it cannot draw
one; there is no paragraph border (`w:pBdr`) either. Every template that divides sections
with a rule is blocked on this.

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

**Purpose.** Reproduce the supplied template: a tracked name, a two-column PROFIL / CONTACT
row, full-width FORMATION and EXPÉRIENCES sections separated by rules, and a two-column
COMPÉTENCES & LANGUES / INTÉRÊTS footer.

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

**Purpose.** The Alexandre Richard template is 40 absolutely-positioned shapes with text
boxes. Nothing in FluentDocx's model can place anything at a coordinate: the document is a
flat list of flowable elements.

**Decision: do not build this.** It is not a missing preset but a different category of
feature — anchored DrawingML groups at EMU coordinates, text boxes, and vector paths for
the timeline. Adding it would put a page-layout concern into an engine whose stated
position (§1, §G.3) is that it is not a layout engine.

**What is offered instead:** D2.2's layout applied to this template's *content* — a
two-column arrangement with timeline markers approximated from characters and bordered
cells. That reads as the same design; it is not the same file.

**Verified:** nothing — this is a recorded decision, and the plan states it rather than
leaving the template's unreachability silent.

---

## Phase E — Signatures

Uses `System.Security.Cryptography.Pkcs` 11.0.0 (MIT, Microsoft first-party). `SignedCms` signs and verifies CMS/PKCS#7 messages; `CmsSigner` and `SignerInfo` configure the signer; RFC 3161 timestamping is available.

**Scope honestly:** signing and verifying a CMS/PKCS#7 message over the document package is achievable. Full OOXML-strict signatures (XAdES with per-part references) are substantially harder and are **out of scope**. The plan states which one is implemented rather than claiming "digital signatures" generically.

**Verified:** a signed document verifies; a tampered document fails verification; unit tests cover both paths.

---

## Phase F — Conversion without new dependencies

DOCX → HTML and DOCX → Markdown. Both walk the in-memory model and emit text — **no new package**, so neither touches the dependency table.

**Verified:** round-trip tests; output is valid for its target format.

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

### G.3 PDF export fidelity — explicitly not pursued

QuestPDF is a different layout engine from Microsoft Word's. Word-grade page fidelity requires a layout engine, which is a different product. This is recorded as a decision, not an oversight: the engine's PDF path stays as it is, covered by smoke tests.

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