# FluentDocx SOLID Audit

**Rewritten 2026-12-06.** The previous revision was dated 2026-11-29 and quoted figures that had
drifted far from the code: 206/206 and 97/97 test counts, a "≥70%" coverage target, and "all six
element types" — against a `CLAUDE.md` gate of **≥95%**, 514 passing tests, and **eleven** element
types. It also described `FluentDocx.Abstractions` and `FluentDocx.Internal` as live assemblies;
both are deleted. Every figure below was measured on the current tree, not carried forward.

---

## Verification baseline

Measured 2026-12-06, after Phase A of the v7 plan (`docs/superpowers/plans/2026-12-06-fluentdocx-v7-plan.md`).

| Check | Result |
|---|---|
| `dotnet build` | 0 errors, net8/9/10 |
| `dotnet test` | **514 passing** — 491 `FluentDocx.Tests` + 23 `FluentDocx.CvStudio.Tests`, 0 failures |
| Coverage, `FluentDocx` | **99.69% line**, 89.46% branch |
| Coverage, `FluentDocx.CvStudio` | **45.56% line** — ⚠ below the ≥95% gate; pre-existing, see §Open |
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

**`WordDocument` — 740 lines, four responsibilities. ⬜ Open (v7 §B.2).**
Element accumulation, the fluent builder API, the template engine (`#region Template engine`,
line 610), and I/O routing all live in one class, plus the DIP factory fields. The template
`#region` moves to `Template/` under §D.1; merge and redaction move to `Operations/` under §C.2.
The fluent surface must not change — `doc.AddParagraph("hi").Save()` is the product's value.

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
- All eleven element types override `Accept(visitor, container)` → `visitor.Visit(this, container)`.
- Both serializers dispatch through it: DOCX via `element.Accept(visitor, null)`, PDF via
  `element.Accept(visitor, column.Item())`. The dispatch loop never changes for a new type.
- `ApplyTo(WordDocument target)` is overridden by the same eleven types, so `CloneForMerge` is
  polymorphic too. Adding an element type is additive-only.

**⬜ Open: `Serializers` holds `public static` *mutable* properties.** Concurrent reads and writes
are not atomic, and the surface is process-global — see §Open below.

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

**⬜ Inverted, not honored — until Phase B.** `WordDocument` does depend on the abstractions
`IDocxSerializer` / `IPdfExporter` rather than on the concrete serializers, which is the shape DIP
asks for. But the abstractions sit *below* the thing they abstract and know nothing about it, and
the factories are process globals. Two consequences remain open:

- **`Serializers.Docx` / `.Pdf` / `.DocxLoader` / `.Redactor` are `public static` settable.**
  Process-global and unsynchronized: an engine with this surface cannot be dropped into two
  applications at once, because whoever sets it last wins for every consumer in the process.
  Worse, `Serializers.Docx` is captured into `WordDocument`'s constructor while
  `Serializers.DocxLoader()` is read at call time — two access paths, two behaviours, one API.
  → v7 §B.1.
- **`IElementVisitor` takes `QuestPDF.Infrastructure.IContainer`.** 13 files under `Model/`
  reference a QuestPDF type, most often in `WordElement.Accept`, and all 11 `Visit` methods in
  `OpenXmlDocxSerializer` take `IContainer? _` and discard it. The DOCX path is compile-time
  coupled to a PDF type it never uses. The interface is `internal`, so no QuestPDF type reaches a
  consumer's public API — but the coupling is real. → v7 §B.3.

---

## Open items

| # | Issue | Principle | Tracked by |
|---|---|---|---|
| 1 | `Serializers` exposes `public static` **mutable** serializer properties | DIP | v7 §B.1 |
| 2 | `WordDocument` owns model + builder + routing + templating in 740 lines | SRP | v7 §B.2 |
| 3 | 13 files under `Model/` reference QuestPDF's `IContainer` | DIP | v7 §B.3 |
| 4 | `FluentDocx.CvStudio` at 45.56% line coverage against the ≥95% gate | Quality gate | v7 Phase H |
| 5 | `Dispose()` is a no-op | LSP | documented; low risk |
| 6 | `FontSize` unguarded against negative / NaN / infinity | Encapsulation | low risk |
| 7 | `Style(name)` accepts empty or whitespace names | Encapsulation | low risk |
| 8 | `OpenXmlDocxSerializer.Serialize` is a 948-line file | SRP | low risk |

Items 1–3 are the reason Phase B exists. Phase B is what makes the engine portable.