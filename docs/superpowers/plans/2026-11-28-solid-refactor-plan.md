# SOLID Refactor Plan — FluentDocx (updated 2026-11-29)

## Objective

Fix remaining SOLID violations. Targets: `dotnet build` clean, **97/97 tests** passing, **coverage ≥ 70%** (88.14%).

---

## Completed Steps

### Step 1 — Wire the Visitor into both serializers (OCP) ✅
Both serializers dispatch via polymorphism: `element.Accept(visitor, ...)`. No `switch(element)` in either loop. All six `Visit` methods present on both `BodyVisitor` implementations.

### Step 2 — Fix QuestPDF rendering issues ✅
- **Table API:** `ElementExtensions.Table(container, ...)` → `container.Table(...)`.
- **Variable shadowing:** `fontSizePt`/`colorVal` in non-heading branch renamed to `runSzPt`/`runClr`.
- **Nullability warnings:** All Visit signatures updated to `IContainer? container`.

### Step 3 — Restore DIP via `Func<>` factories ✅
```csharp
public static Func<IDocxSerializer> Docx { get; set; } = () => CreateDocx();
public static Func<IPdfExporter>   Pdf   { get; set; } = () => CreatePdf();
```
WordDocument internal constructor accepts optional `Func<>` overrides, defaults to factory properties. No public API break.

### Step 4 — Wire `RunPropertyMapper` (remove dead code) ✅
Inlined half-point conversion and 4-script RunFonts replaced with `RunPropertyMapper.FontSizeHalfPoints(pts)` and `.BuildRunFonts(name)` across styles, paragraph-level, run-level, and standalone `ToRun`.

### Step 5 — Make `CloneForMerge` polymorphic (OCP + SRP) ✅
**Problem:** `switch(element)` handled only 2 of 6 element types. WordImage, WordHyperlink, WordListItem, and WordSection were silently dropped during Merge operations.

**Fix:** Added `internal abstract void ApplyTo(WordDocument target)` on `WordElement`. Each subclass overrides it to clone itself into the target. Replaced switch loop with:
```csharp
foreach (var element in _elements)
    element.ApplyTo(clone);  // polymorphic dispatch
```

**Files changed:** WordElement (abstract method added), WordParagraph/WordTable/WordSection/WordImage/WordHyperlink/WordListItem (ApplyTo implementations), WordDocument (CloneForMerge rewritten, internal `AddElement` helper added).

---

## Remaining Work (low priority)

### Step 6 — Model invariants (encapsulation)
- `WordDocument.Style(name)` reject empty/whitespace name (in addition to null).
- Guard `FontSize` on WordRun/WordStyle/WordParagraph against negative / NaN / infinity.

### Step 7 — Moderate SRP extraction of `OpenXmlDocxSerializer`
The ~140-line `Serialize` method is the largest unit. Private methods are cohesive, but consider extracting header/footer building into a small static helper for testability.

---

## Verification checklist

- [x] `dotnet build` — 0 errors, net8/9/10 (1 pre-existing test warning)
- [x] `dotnet test` — 97/97 passing
- [x] Coverage ≥ 70% (**88.14%** current)
- [x] No `switch(element)` in serializer dispatch loops or CloneForMerge
- [x] `Serializers.Docx/Pdf` are overridable `Func<>` properties
- [x] No new public API surface (DIP ctor is internal, AddElement is internal)

## Risk register

1. **Visitor adds ceremony** — mitigated by the OCP payoff; six Visit overrides scale with element count instead of two growing switches.
2. **CloneForMerge polymorphism adds per-element method calls** — minimal overhead in a batch Merge (N documents), not a hotspot.
3. **DIP ctor touches WordDocument construction** — the ctor is internal; `Create()`/`Create(path)` unchanged; only advanced injection uses the new ctor.
