# FluentDocx SOLID Audit

**Rewritten 2026-12-06.** The previous revision was dated 2026-11-29 and quoted figures that had
drifted far from the code: 206/206 and 97/97 test counts, a "≥70%" coverage target, and "all six
element types" — against a `CLAUDE.md` gate of **≥95%**, 524 passing tests, and **eleven** element
types. It also described `FluentDocx.Abstractions` and `FluentDocx.Internal` as live assemblies;
both are deleted. Every figure below was measured on the current tree, not carried forward.

> **Status note (2026-12-07, extended 2026-12-12).** This is a dated audit of the tree after v7
> Phase B; its figures (559 tests, 99.60% line, net8/9/10, QuestPDF as a dependency) are a record
> of that moment, not the current state, and are left intact. The tree has moved since — v7 §D3/§D4
> (python-docx formatting parity), §E.0 (deterministic serialisation), §E (signatures), §F
> (conversion) and Phase G (the Skia PDF engine, QuestPDF removed, net10-only) have landed. For the
> current feature state see `docs/features.md` and `CLAUDE.md`; for current test and coverage
> figures, run `dotnet test --collect:"XPlat Code Coverage"`.

---

## Verification baseline

Measured 2026-12-06, after all of Phase B of the v7 plan (`docs/superpowers/plans/2026-12-06-fluentdocx-v7-plan.md`).

| Check | Result |
|---|---|
| `dotnet build` | 0 errors, net8/9/10 |
| `dotnet test` | **559 passing** — 536 `FluentDocx.Tests` + 23 `FluentDocx.CvStudio.Tests`, 0 failures |
| Coverage, `FluentDocx` | **99.60% line**, 89.40% branch |
| Coverage, `FluentDocx.CvStudio` | **33.22% line**, 23.71% branch — ⚠ below the ≥95% gate; pre-existing, see §Open |
| Solution | **5 projects** — `FluentDocx`, `.Tests`, `.CvStudio`, `.CvStudio.Tests`, `.Samples` |
| Core dependencies | `DocumentFormat.OpenXml` 3.5.1 + `QuestPDF` 2026.9.2, nothing else |

---

## What Phase A changed

| Before | After |
|---|---|
| 9 projects, 4 dead or broken | **5 projects**, all live |
| `FluentDocx.Abstractions` — 20 public interfaces, 16 with zero implementers | **Deleted** |
| `FluentDocx.Internal` — 8 helpers, all `internal`, no `InternalsVisibleTo`, zero consumers | **Deleted** |
| `FluentDocx.Commands` — no consumer; `CommandFactory.Create` threw for its own defaults | **Deleted** |
| `FluentDocx.Events` — no consumer; `Publish<T>()` threw for every event type | **Deleted** |
| Four interfaces declared twice, type-erased and typed | **Typed only.** No `object`-typed serializer parameter remains |
| `FluentDocx/Internal/` folder, two namespaces, one colliding with a deleted project | `Model/` + `Serialization/`; folder, namespace and assembly agree for every file |
| `Diag.cs` — 30 lines, zero `Assert.` calls | **Deleted** |

### The three defects the erasure was causing

All three are gone with `FluentDocx.Abstractions`:

1. **The typed interface was unreachable through the factory.** `WordDocument` held
   `Func<Abstractions.IDocxSerializer>`, so `_docxFactory().Serialize(this, stream)` bound to the
   *erased* member and boxed `this`, which `OpenXmlDocxSerializer` immediately unboxed.
2. **`Redact` was a trap.** It hard-downcast `(IDocxRedactor)Serializers.Redactor()`, so a caller
   holding a type-erased-only redactor got `InvalidCastException`. The factory is typed now, so no
   cast exists.
3. **Unimplemented members were codified as correct.** All three redactors threw
   `NotImplementedException` from the erased `Redact(Stream, Stream)`, and
   `RedactorInterfaceTests` asserted the throw as expected behaviour.

### A test-isolation defect found along the way

`V4IntegrationTests.Merge_DisposesPerRecord_DoesNotLeak` derived its merge *output directory* from
a temp **file** name, which made it the system temp root — and then deleted every `*.docx` found
there. It removed files it did not create, and failed unrelated tests that happened to hold a
`.docx` in that directory. Fixed in `1d377fc`; the test now uses its own directory.

---

## Per-principle audit

### SRP — Single Responsibility Principle

**`WordDocument` — ✅ Resolved in B.2.** It was 782 lines spanning element accumulation, the
fluent builder API, the template engine and I/O routing. It is now the *builder* only: it
accumulates and returns `this`. The other three responsibilities have their own classes:

| Responsibility | Now lives in | Lines |
|---|---|---|
| Content — elements, styles, properties, header/footer, orientation, watermark | `Model/DocumentModel.cs` | 101 |
| I/O routing — which writer a path selects, sync and async | `Serialization/DocumentOutput.cs` | 157 |
| Token substitution — `{{key}}` across fragmented runs | `Template/TokenReplacer.cs` | 83 |
| Batch rendering — one document per record | `Template/BatchRenderer.cs` | 101 |
| Fluent accumulation — the `Add*` surface a caller chains | `Model/WordDocument.cs` | 618 |

Two things worth recording about the split:

- **The fluent surface did not change.** `doc.AddParagraph("hi").Save()` still works, and every
  public member kept its signature. `WordDocument` delegates; it does not re-shape.
- **`ApplyTo` now targets the model, not the document.** It used to take a `WordDocument`, which
  meant an element's clone path reached back into the fluent builder — `WordSection.ApplyTo`
  literally called `target.AddSection()`. It takes a `DocumentModel` now, so the model layer no
  longer depends on the builder layer.

**What remains in `WordDocument`:** the static `Load` / `Merge` / `MergeAsync` / `Append` /
`Redact` entry points. Those are document *operations*, which v7 §C.2 moves to `Operations/`;
they are not one of the four categories §B.2 names, so they stay until that step lands.

**`OpenXmlDocxSerializer` — 948 lines. ⬜ Open, low risk.**
`Serialize` orchestrates package creation, header/footer parts, styles, numbering, image dedup,
metadata and visitor dispatch. The per-element helpers are cohesive private statics; extracting
them would be structural churn without behavioural benefit.

**`QuestPdfExporter` — 430 lines.** Acceptable for a single exporter. ✅

**`RunPropertyMapper` — ✅.** An `internal static` helper in `Serialization/`, matching its
namespace and folder, with `OpenXmlDocxSerializer` as its only consumer.

### OCP — Open/Closed Principle

**✅ Strong — the best-installed pattern in the repo.**

- `IElementVisitor` (`Model/`, `internal`) with **eleven** `Visit` overloads.
- All eleven element types override `Accept(visitor, target)` → `visitor.Visit(this, target)`.
- Both serializers dispatch through it: DOCX via `element.Accept(visitor, null)`, PDF via
  `element.Accept(visitor, column.Item())`. The dispatch loop never changes for a new type.
- `ApplyTo(DocumentModel target)` is overridden by the same eleven types, so cloning and merging
  are polymorphic too. Adding an element type is additive-only.

**✅ Resolved in Phase B.1.** `Serializers` is deleted; configuration is per document via
`EngineOptions`. See §Open for what remains.

### LSP — Liskov Substitution Principle

**✅ Element subtypes substitute correctly.** Each of the eleven overrides delegates to its
matching `Visit` overload; no preconditions or postconditions are weakened.

**⬜ `WordDocument.Dispose()` is a no-op.** Documented in comments. It breaks the `IDisposable`
contract's spirit if a caller expects cleanup, though the only resource consumed — the stream — is
managed externally.

### ISP — Interface Segregation Principle

**✅ Now satisfied.** The four serialization contracts each have exactly one member, because that
is all any implementer wants. Sixteen zero-implementer interfaces and five never-thrown exception
types were removed with `Abstractions`.

### DIP — Dependency Inversion Principle

**✅ Honored — B.1 and B.3 both landed.** `WordDocument` depends on the abstractions
`IDocxSerializer` / `IPdfExporter` rather than on the concrete serializers, which is the shape DIP
asks for. The abstractions still sit *below* the thing they abstract and know nothing about it, but
neither consequence of that remains:

- ~~**`Serializers.Docx` / `.Pdf` / `.DocxLoader` / `.Redactor` are `public static` settable.**~~
  **Fixed in B.1.** `Serializers` is deleted. `EngineOptions` — an immutable record with
  `init`-only factories — is passed to `Create` / `Load` / `Merge` and held by the document for its
  lifetime, so two documents in one process cannot interfere. The two-access-path inconsistency is
  gone: every strategy is read from the document's own options.
- ~~**`IElementVisitor` takes `QuestPDF.Infrastructure.IContainer`.**~~ **Fixed in B.3.** 13 files
  under `Model/` referenced a QuestPDF type, and all 11 `Visit` methods in `OpenXmlDocxSerializer`
  took `IContainer? _` and discarded it — the DOCX path was compile-time coupled to a PDF type it
  never used. `Model/` now names `IRenderTarget`, a render-target abstraction the model owns and
  knows nothing about; `Serialization/QuestPdfRenderTarget` is the PDF exporter's implementation
  over its container. No file under `Model/` references QuestPDF any more. The downcast back to
  `IContainer` happens once, in `QuestPdfExporter.BodyVisitor.Container` — in the layer that
  already references the engine.

  It is worth being explicit about what `IRenderTarget` is *not*: it has no members. The operations
  a renderer needs belong to the renderer's engine, so declaring them on the abstraction would
  mean restating QuestPDF's container API in domain terms for no caller's benefit. The type exists
  to keep the name out of `Model/`, not to describe rendering.

---

## Open items

| # | Issue | Principle | Tracked by |
|---|---|---|---|
| 1 | ~~`Serializers` exposes `public static` **mutable** serializer properties~~ | DIP | ✅ Fixed — B.1 |
| 2 | ~~`WordDocument` owns model + builder + routing + templating in 782 lines~~ | SRP | ✅ Fixed — B.2 |
| 3 | ~~13 files under `Model/` reference QuestPDF's `IContainer`~~ | DIP | ✅ Fixed — B.3 |
| 4 | `FluentDocx.CvStudio` at 33.22% line coverage against the ≥95% gate | Quality gate | v7 Phase H |
| 5 | `Dispose()` is a no-op | LSP | documented; low risk |
| 6 | `FontSize` unguarded against negative / NaN / infinity | Encapsulation | low risk |
| 7 | `Style(name)` accepts empty or whitespace names | Encapsulation | low risk |
| 8 | `OpenXmlDocxSerializer.Serialize` is a 948-line file | SRP | low risk |
| 9 | `DocumentModel.CloneContent` copies elements only — a batch render of a template that registers styles or a header loses them per record | Correctness | v7 §D.1 |
| 10 | `WordDocument` still hosts the static `Load` / `Merge` / `Append` / `Redact` entry points | SRP | v7 §C.2 |

Phase B is complete. What it bought: the engine has no process-global state, no class owns more
than one responsibility, and `Model/` references no serialization library — so it can be dropped
into another application without dragging either along.

**B.4 proved it.** `FluentDocx.Samples` now exercises the whole public surface — every
`WordDocument` method, every public element type, all four `EngineOptions` strategies and the four
serialization interfaces — while referencing `FluentDocx` and nothing else, with no
`InternalsVisibleTo`. `FluentDocx.Tests/PublicBoundaryTests.cs` covers what Samples cannot: it
reflects over the exported surface and asserts that no public member exposes a QuestPDF, Open XML,
PdfPig or SkiaSharp type, and that `InternalsVisibleTo` names `FluentDocx.Tests` and no one else.
Samples only proves the members it happens to call; the reflection test covers the rest.