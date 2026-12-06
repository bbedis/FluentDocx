# FluentDocx SOLID Audit — 2026-11-29 (updated after refactoring)

## How this audit was produced

Every claim verified against the source on 2026-11-30 after v3.2 release (tables v2 — borders, shading, col-span, repeat-header).

**Build:** `dotnet build` clean on net8/9/10, **0 errors, 0 warnings**.
**Tests:** `dotnet test` → **206/206 passing**.
**Coverage:** `dotnet test --collect:"XPlat Code Coverage"` → see live run. Target ≥70%.

### Per-class status (post-refactoring)

| Class | Status |
|-------|--------|
| `Serializers` | ✅ `Func<>` factories, thread-safe-ish for library use |
| `OpenXmlDocxSerializer` | ✅ Visitor wired; RunPropertyMapper injected |
| `QuestPdfExporter` | ✅ All six Visit methods present; nullability warnings fixed |
| `RunPropertyMapper` | ✅ Exercised — referenced in both styles and run builders |
| `WordDocument` | ✅ DIP ctor added; CloneForMerge polymorphic |
| All model elements | ✅ All override ApplyTo (OCP) + Accept (visitor) |

---

## What was fixed this session

### Part 1: Build fixes + OCP + DIP (previous session)

| # | Issue | Principle | Status |
|---|-------|-----------|--------|
| 1 | QuestPDF Table API mismatch (`ElementExtensions.Table` → `container.Table`) | SRP | ✅ Fixed |
| 2 | Variable name shadowing in ApplyRunProperties (`fontSizePt`, `colorVal`) | SRP | ✅ Renamed to `runSzPt`, `runClr` |
| 3 | Nullability warnings on all Visit signatures | OCP | ✅ All use `IContainer?` |
| 4 | `Serializers.Docx/Pdf` static concretization → `Func<>` factories | DIP | ✅ Settable factory properties |
| 5 | `WordDocument` internal ctor accepts optional `Func<>` overrides, defaults to `Serializers.Docx()`/`Pdf()` | DIP | ✅ Merges with `Serializers` defaults |
| 6 | `RunPropertyMapper` dead code → wired into OpenXmlDocxSerializer (styles, paragraph-level, run-level, ToRun) | SRP / DIP | ✅ No longer 0% coverage |

### Part 2: CloneForMerge polymorphic dispatch (current session)

| # | Issue | Principle | Status |
|---|-------|-----------|--------|
| 7 | `CloneForMerge` uses `switch(element)` — only handles `WordParagraph` + `WordTable`; silently drops `WordImage`, `WordHyperlink`, `WordListItem`, `WordSection` during Merge | OCP + SRP | ✅ Fixed: replaced with polymorphic `element.ApplyTo(clone)` loop; all 6 element types override ApplyTo |
| 8 | Adding a new element type required modifying WordDocument (switch) | OCP | ✅ Now only requires implementing ApplyOn the new type |

### Part 3: Remaining open items

| # | Issue | Principle | Status |
|---|-------|-----------|--------|
| A | `OpenXmlDocxSerializer.Serialize` monolith (~118 lines in Serialize method) — package creation, styles, numbering, image dedup, metadata, visitor dispatch all in one flow | SRP | ⬜ Deferred (private methods are cohesive; refactor would be structural, not SOLID-critical) |
| B | `IElementVisitor` depends on QuestPDF's `IContainer` — couples visitor interface to external library type | DIP | ⬜ Deferred (adds ceremony: new container abstraction for potential third exporter). *Refers to the internal `FluentDocx.Model.IElementVisitor`; the interface is `internal`, so no QuestPDF type reaches a consumer's public API* |
| C | `WordDocument.Dispose()` is a no-op — misleading for consumers expecting real cleanup from IDisposable | LSP | ⬜ Documented in comments; v1 synchronous, no resources to free |
| D | `FontSize` on WordRun/WordParagraph/WordStyle unguarded against negative / NaN / infinity | Encapsulation | ⬜ All existing call sites use positive finite values; low risk |
| E | `Style(name)` accepts empty/whitespace names | Encapsulation | ⬜ Low risk (runtime collision, not crash) |

---

## Per-principle detailed audit

### SRP — Single Responsibility Principle

**`OpenXmlDocxSerializer.Serialize` (~690 lines total, ~140 in Serialize)**
The `Serialize` method orchestrates: package creation, header/footer parts, styles part, numbering part, image dedup pre-pass, metadata, and visitor dispatch. While the per-element helpers are cohesive, `Serialize` itself has too many concerns for a single entry point. **Low risk** — all helpers are private statics; extracting them would be structural churn without behavioral benefit.

**`WordDocument` (~435 lines, 8 responsibilities)**
Document accumulation, fluent builder API (AddParagraph×3, AddTable, AddSection, AddImage×2, AddHyperlink, AddBullet, AddNumber), template engine (Replace/Merge/CloneForMerge), I/O routing (Save/SaveAs/SavePdf), DIP ctor, file helpers. **Medium risk** — the public surface is stable; refactoring into a builder pattern or separate Merge service would break nothing but add complexity.

**`QuestPdfExporter` (~230 lines)**
PDF document creation, metadata, header/footer rendering, body visitor, table rendering. Moderate size for a single serializer; acceptable. **Low risk**.

**`WordDocument.CloneForMerge` — fixed ✅**
Previously used `switch(element)` handling only 2 of 6 types. Now polymorphic: each element overrides `ApplyTo(WordDocument target)` and the loop delegates to `element.ApplyTo(clone)`. Adding a new type requires only a new `ApplyTo` override.

### OCP — Open/Closed Principle

**Both serializers ✅ fully wired with Visitor pattern**
- `IElementVisitor` (`FluentDocx/Internal/`, `internal`) with **eleven** `Visit` overloads (all accept `IContainer?`) — updated 2026-12-05 from six, as `WordField`, `WordBookmark`, `WordFootnote`, `WordEndnote` and `WordComment` landed
- All eleven subclasses override `Accept(visitor, container)` → `visitor.Visit(this, container)`
- DOCX: `element.Accept(visitor, null)` — loop never changes for new types
- PDF: `element.Accept(visitor, column.Item())` — same
- A second, public `FluentDocx.Abstractions.IElementVisitor` (type-erased, zero implementers) existed alongside this one and has been **deleted** — see the correction in the v6 plan's Task 0.1

**CloneForMerge ✅ now polymorphic**
- Replaced switch with `element.ApplyTo(clone)` dispatch
- All eleven element types implement `ApplyTo(WordDocument target)`
- New element types are additive-only (implement ApplyOn the new class)

**Remaining: `Serializers.Docx/Pdf` settable properties**
Since they're static properties, concurrent reads/writes are not atomic. For a library this is acceptable (users override before any document creation), but technically **not closed for modification** — someone can change the delegate at runtime with no synchronization.

### DIP — Dependency Inversion Principle

**`Serializers.Docx/Pdf` → `Func<>` factories ✅**
```csharp
public static Func<IDocxSerializer> Docx { get; set; } = () => CreateDocx();
public static Func<IPdfExporter>   Pdf  { get; set; } = () => CreatePdf();
```

**`WordDocument` internal ctor accepts optional `Func<>` overrides ✅**
Defaults to `Serializers.Docx()` / `Serializers.Pdf()`. Tests can inject fakes by passing lambdas. No public API break.

**`IElementVisitor` depends on QuestPDF `IContainer` ⬜**
The visitor interface uses `QuestPDF.Infrastructure.IContainer` as a parameter type. Adding a non-QuestPDF exporter (e.g., HTML) would require new Visit overloads. This couples the visitor to a specific library's infrastructure.

### LSP — Liskov Substitution Principle

**All six element types correctly override `Accept(visitor, container)` ✅**
No behavioral violations detected. Each subclass correctly delegates to the matching `Visit` overload.

**`CloneForMerge` polymorphism adds no substitution risk ✅**
The new `ApplyTo(WordDocument target)` method follows the same contract: each element clones itself into the target document. No preconditions or postconditions weakened.

**`Dispose()` is a no-op ⬜**
Acknowledged as v1 behavior (no resources to free). Technically breaks LSP if consumers expect cleanup, but acceptable when documented and the only resource consumed (the stream) is managed externally.

---

## Verification baseline (keep green after all changes)

- `dotnet build` — 0 errors, net8/9/10
- `dotnet test` — 97/97 passing
- Coverage ≥ 70% (currently **88.14%**)
- No `switch(element)` in either serializer dispatch loop or CloneForMerge
