# FluentDocx v5 — Feature Completing Slice

Date : 2026-12-03
Statut : draft (slice 1 of n)

## Goal

Ship the features whose types exist in Model but lack public fluent API methods, plus
add image rotation and per-table-cell borders. All changes are additive — no existing method
signatures change. The `WordDocument` surface grows new `.Landscape()`, `.Watermark(...)`,
`.Rotation(...)`, and cell-level border helpers. Both serializers (`.docx` + PDF) gain
support. Tests pass at every step.

## SOLID & Design Pattern Pledge — Primary Rule

All v5 features must respect these principles. No exceptions:

| Principle | Enforcement in v5 |
|---|---|
| **SRP** | `WordDocument` is model + fluent entry point only. It never renders OOXML or QuestPDF. Watermark and orientation logic lives in serializer implementations — `WordDocument.SetWatermark()` sets an internal property; `QuestPdfExporter` owns the PDF rendering, `OpenXmlDocxSerializer` owns the .docx injection. Neither serializer modifies the other's domain. |
| **OCP** | Adding a new feature (e.g. watermark in v5) requires no changes to existing `Accept()` / `Visit()` dispatch or to the signatures of existing fluent methods. New element types need a new `IElementVisitor.Visit()` override; extending serializer behavior for existing elements uses polymorphic `ApplyTo` on model types, not edits to the `WordDocument` class. |
| **LSP** | Any `IDocxSerializer` or `IPdfExporter` implementation can replace the default without changing external behavior. Both interfaces are used exclusively through static factory calls (`Serializers.Docx()`, `Serializers.Pdf()`). v5 adds no new interface methods or parameters to existing public signatures. |
| **DIP** | The model layer (`FluentDocx.Model`) depends only on abstractions in `FluentDocx.Serialization`. `WordDocument` never imports `DocumentFormat.OpenXml` or `QuestPDF` types. Watermark and orientation are simple data — no cross-layer leakage. |
| **ISP** | `IDocxSerializer.Serialize(doc, stream)` and `IPdfExporter.Export(doc, stream)` have exactly one method each. v5 adds behavior inside the single method body; it does not add interface methods or require callers to implement no-op stubs. |

### Design Patterns Used

| Pattern | Where | Why |
|---|---|---|
| **Builder (fluent)** | `WordDocument.SetWatermark()`, `.Landscape()`, `.AddParagraph(p => p.Bold())` | Chainable configuration — each method returns `this`. Matches existing fluent API style. |
| **Visitor** | `IElementVisitor.Visit(element, container)` | Polymorphic dispatch from serializer to model. Adding a new element type (e.g. watermark) only needs a new `Visit()` override, not edits to the dispatch loop. |
| **Strategy** | `IDocxSerializer` / `IPdfExporter` — swap implementations | Watermark renders differently in .docx (OOXML `<w:bg>`) vs PDF (QuestPDF canvas overlay). The serializer strategy encapsulates this divergence; callers use the same fluent API. |
| **Facade** | `WordDocument` hides serializer complexity | Callers call `doc.SetWatermark("DRAFT").SavePdf("out.pdf")`. No knowledge of `<sectPr>`, QuestPDF page composition, or canvas transforms needed. |
| **Component** | `IComponent` in QuestPDF for watermark rendering | Watermark repeats across every PDF page. `IComponent` is the QuestPDF idiom for per-page reusable overlays. Matches the library's existing use of visitor + polymorphism. |

## Existing State Snapshot

| Component | Current State |
|---|---|
| **Model classes** | `WordDocument`, `WordParagraph`, `WordRun`, `WordTable`, `WordRow`, `WordCell`, `WordImage`, `WordHyperlink`, `WordListItem`, `WordStyle`, `WordBorder`, `WordColor`, `WordPageOrientation` (enum), `WordWatermark` (class) |
| **Public fluent API** | `AddHeading`, `AddParagraph`, `AddTable`, `Header`, `Footer`, `AddImage`, `AddHyperlink`, `AddBullet`, `AddNumber`, `Style`, `Properties`, `Replace`, `Merge<T>`, `Redact`, `Save`, `SavePdf` |
| **Missing fluent API** | No method sets `WatermarkContent`. No method sets `PageOrientation`. No `.Rotation()` on `WordImage`. Table borders only whole-table (`Borders(whole)`). Cell borders not individually configurable. |
| **Serializers** | `.docx`: writes elements via visitor, supports watermark injection in `<sectPr>`. PDF: QuestPDF-based, no rotation rendering for images, table borders rendered at grid level only. |
| **Tests** | ~285 tests pass (net10). V4IntegrationTests covers Load/Append/Merge/Redact. No tests touch `Watermark` or `PageOrientation`. Coverage ≥95% (hard rule in `CLAUDE.md`). |

---

## Feature Inventory — Add vs Update vs New

### A. Wire up existing Model types to public API

| Feature | Model exists? | Needs fluent method | Action |
|---|---|---|---|
| **Watermark** | `WordWatermark` class + `WatermarkContent` prop on `WordDocument` | Yes: `SetWatermark(text, color?, size?)` → returns `this` | Add method to `WordDocument`, wire `.docx` (done) + PDF renderer |
| **PageOrientation** | `WordPageOrientation` enum + `PageOrientation` prop on `WordDocument` | Yes: `Landscape()` / `Portrait()` → returns `this` | Add methods to `WordDocument`, wire `.docx` (done) + PDF renderer |

Both are already wired in `OpenXmlDocxSerializer`. Only the PDF side needs updating,
plus public fluent entry points on `WordDocument`.

### B. New features (Model types don't exist yet)

| Feature | Model type needed | Fluent API | Impact scope |
|---|---|---|---|
| **Image rotation** | Extend `WordImage` with `RotationDeg` property | `AddImage(...).Rotation(deg)` builder pattern on `WordImage` | `.docx`: `wp:extent` + `wp:stretch` + `a:rotate` in drawing part. PDF: QuestPDF `Canvas.Image(...).Rotate()` |
| **Per-cell borders** | Extend `WordCell` with `Borders`, `BorderTop`, etc. (like `WordTable.Borders()`) | `cell.Borders(WordBorder.Single, WordColor.Black)` | `.docx`: emit `w:cBdr` per cell in `ToCell()`. PDF: draw cell borders from shading area if set |
| **Per-table borders refinement** | Add `BordersExceptBottom()` etc. shorthand to `WordTable` | Convenience methods using existing `BorderStyle` | Read-only — just fluent shorthands |

---

## Implementation Plan — Phase 1 (Watermark + PageOrientation)

> **Spec for agentic workers:** Use `caveman:cavecrew-builder` or execute these tasks
> sequentially. Each task is self-contained and testable. Run `dotnet test` after each.

### Task 1. Add public watermark API to `WordDocument`

**Files:** `FluentDocx/Model/WordDocument.cs`

```csharp
/// <summary>Sets a document-wide watermark text.</summary>
public WordDocument SetWatermark(string text, WordColor? color = null, double? fontSize = null)
{
    ArgumentNullException.ThrowIfNull(text);
    WatermarkContent = new WordWatermark
    {
        Text = text,
        Color = color,
        FontSize = fontSize ?? 42,
    };
    return this;
}

/// <summary>Clears any previously set watermark.</summary>
public WordDocument ClearWatermark()
{
    WatermarkContent = null;
    return this;
}
```

**Why internal → public now:** `WatermarkContent` is currently `internal`. No change — the fluent method is the *only* public way to set it.

### Task 2. Add page orientation API to `WordDocument`

**Files:** `FluentDocx/Model/WordDocument.cs`

```csharp
/// <summary>Switches the document page layout to landscape.</summary>
public WordDocument Landscape()
{
    PageOrientation = WordPageOrientation.Landscape;
    return this;
}

/// <summary>Switches the document page layout to portrait (default).</summary>
public WordDocument Portrait()
{
    PageOrientation = WordPageOrientation.Portrait;
    return this;
}
```

### Task 3. Wire `PageOrientation` in QuestPdfExporter

**Files:** `FluentDocx/Serialization/QuestPdfExporter.cs`

Current PDF hardcodes:
```csharp
page.Size(PageSizes.A4); // always portrait
```

Change to:
```csharp
var size = doc.PageOrientation == WordPageOrientation.Landscape
    ? PageSizes.A4.Landscape()
    : PageSizes.A4.Portrait();
page.Size(size);
```

### Task 4. Wire watermark rendering in QuestPdfExporter

**Files:** `FluentDocx/Serialization/QuestPdfExporter.cs`

After building the page content column, inject a centered watermark string across
every page. QuestPDF approach: use `page.Footer()` or `Canvas` overlay on each page.

```csharp
// In Export(): after page definition, before rendering elements
if (doc.WatermarkContent is { Text: not null and not "" } wm)
{
    var color = Color.ParseHex(wm.Color?.Hex ?? "808080");
    var fontSize = wm.FontSize;
    // Use QuestPDF Canvas overlay via page.Options() or custom component
    page.PageBackground(() => new WatermarkRenderer(wm.Text, color, fontSize));
}
```

Where `WatermarkRenderer` implements `IComponent`:
```csharp
private sealed class WatermarkRenderer : IComponent
{
    private readonly string _text;
    private readonly Color _color;
    private readonly double _fontSize;

    public WatermarkRenderer(string text, Color color, double fontSize) =>
        (_text, _color, _fontSize) = (text, color, fontSize);

    public void Compose(IComponentContainer container)
    {
        // QuestPDF doesn't provide direct canvas access in IComponent.
        // Render as a centered span on each page via custom Layout:
        container.Content()
            .AlignCenter()
            .Rotate(45)
            .Text(_text)
            .FontSize(_fontSize)
            .TextColor(_color);
    }
}
```

**Note:** QuestPDF `IComponent` renders per-page, which is exactly what watermark needs. The 45° rotated centered text overlay works for both Portrait and Landscape pages.

### Task 5. Add tests

**Files:** New / update test classes

| Test | What it verifies |
|---|---|
| `SetWatermark(text)` sets `WatermarkContent` | Model state after fluent call |
| `SetWatermark(text, color)` passes color through | Color serialization in both backends |
| `Landscape()` changes page orientation | `.docx` has landscape pageSize attrs. PDF page is landscape dimensions |
| `Portrait()` resets to default | Same as above but portrait |
| Watermark rendered in .docx `<sectPr>` | Inspect serialized XML or loaded round-trip |
| Watermark visible in PDF output | Render PDF, inspect text overlay (or smoke test: file renders without error) |
| PageOrientation applied in both header/footer sectPr | Both `ToSectionProperties` calls carry the orientation |
| Null/empty watermark text throws or is no-op | Defensive behavior |
| Watermark with custom color and size serializes correctly | .docx attribute check, PDF visual check |

**File to create:** `FluentDocx.Tests/Serialization/WatermarkOrientationTests.cs`

Test cases (20–30 lines each):
1. Fluent methods return same instance (chainable)
2. Landscape produces correct OOXML pageSize dimensions
3. Watermark text injected into `<sectPr>` of .docx package
4. PDF with watermark renders without error and contains rotated text
5. Round-trip: create → save .docx → load back → watermark preserved
6. Multiple calls to `SetWatermark` overwrite previous value

### Task 6. Update README.md

Add a new "Features" section snippet listing Watermark + PageOrientation as supported.

---

## Implementation Plan — Phase 2 (Image Rotation + Per-Cell Borders)

> **Deferred until Phase 1 passes.** These require extending `WordImage` and `WordCell`,
which adds more serialization surface and test coverage targets.

### Task 7. Add image rotation to `WordImage`

**Files:** `FluentDocx/Model/WordImage.cs`, `FluentDocx/Serialization/OpenXmlDocxSerializer.cs`, `FluentDocx/Serialization/QuestPdfExporter.cs`

```csharp
public sealed class WordImage : WordElement
{
    // ... existing members ...

    /// <summary>Rotation in degrees clockwise (0–360). Default: 0.</summary>
    public double RotationDeg { get; set; }

    internal WordImage(byte[] data, string format, double? widthPt = null, double? heightPt = null)
        : this(data, format, null, null, 0.0) { } // overload with rotation

    internal WordImage(byte[] data, string format, double? widthPt, double? heightPt, double rotationDeg)
    {
        if (data == null) throw new ArgumentNullException(nameof(data));
        Data = data;
        Format = format ?? throw new ArgumentException(...);
        WidthPt = widthPt;
        HeightPt = heightPt;
        RotationDeg = rotationDeg;
    }
}
```

**Fluent API addition (on WordDocument, not on WordImage directly — builder pattern):**
```csharp
public WordDocument AddImage(byte[] data, string format, Action<WordImageBuilder> configure)
{
    var img = new WordImage(data, format);
    var builder = new WordImageBuilder(img);
    configure(builder);
    _elements.Add(img);
    return this;
}

// Alternatively: add .Rotation(double deg) directly to WordImage as a property setter.
```

**Simplest approach (additive, minimal API surface):**
Add `double RotationDeg` property to `WordImage`. Users set it after creation:
```csharp
var img = new WordImage(bytes, "png");
img.RotationDeg = 90; // or use a builder method if we want fluent
_elements.Add(img);
```

Or as a convenience overload on `AddImage`:
```csharp
public WordDocument AddImage(byte[] data, string format, double? widthPt = null, double? heightPt = null, double rotationDeg = 0)
```

### Task 8. Serialize rotation in OpenXmlDocxSerializer

**Files:** Same as above — the `.docx` image rendering section (where `WordImage` is converted to OOXML drawing elements).

For `.docx`: Add `<a:transform><a:flip r:axis="x" /></a:transform>` or use `<a:extLst>/<a:cxAbsSpin>` in the drawing part. For 90°/180°/270°, emit the corresponding `wp:extent` swap (swap width/height).

### Task 9. Render rotation in QuestPdfExporter

**Files:** `FluentDocx/Serialization/QuestPdfExporter.cs`

```csharp
// In the image rendering visitor method:
var pdfImg = canvas.Image(image.Data);
if (image.RotationDeg > 0)
    pdfImg = pdfImg.Rotate(image.RotationDeg);
```

QuestPDF `IImageProvider` has no `.Rotate()` on the returned `IImage`. Use the Canvas overlay:
```csharp
canvas
    .DrawRect(0, 0, imageWidth, imageHeight)
    .Overlay(inner => inner.DrawImage(imageData))
    // Better approach: use canvas.Transform()
    .SaveContext()
    .Translate(centerX, centerY)
    .Rotate(rotationDeg)
    .Translate(-centerX, -centerY)
    .DrawImage(imageData, x, y, width, height)
    .RestoreContext();
```

### Task 10. Add per-cell borders to `WordCell`

**Files:** `FluentDocx/Model/WordCell.cs`, `FluentDocx/Serialization/OpenXmlDocxSerializer.cs`, `FluentDocx/Serialization/QuestPdfExporter.cs`

```csharp
public sealed class WordCell : WordElement
{
    // ... existing members ...

    /// <summary>Border style for this cell. null = inherit from table.</summary>
    public WordBorder? BorderStyle { get; set; }

    /// <summary>Border color for this cell.</summary>
    public WordColor? BorderColor { get; set; }

    /// <summary>Which sides to apply the border to (bitmask). Default: All.</summary>
    public WordCellBorderSides Borders { get; set; } = WordCellBorderSides.All;
}
```

Add new enum `WordCellBorderSides` (flags):
```csharp
[Flags]
public enum WordCellBorderSides
{
    None = 0,
    Top = 1,
    Right = 2,
    Bottom = 4,
    Left = 8,
    All = Top | Right | Bottom | Left,
}
```

**Fluent API additions (on `WordCell`):**
```csharp
public WordCell Borders(WordCellBorderSides sides, WordBorder style, WordColor? color = null)
{
    Borders = sides;
    BorderStyle = style;
    BorderColor = color;
    return this;
}

public WordCell TopBorder(WordBorder style, WordColor? color = null) =>
    Borders(WordCellBorderSides.Top, style, color);

public WordCell BottomBorder(WordBorder style, WordColor? color = null) =>
    Borders(WordCellBorderSides.Bottom, style, color);

// etc.
```

### Task 11. Serialize per-cell borders in OpenXmlDocxSerializer

**Files:** `FluentDocx/Serialization/OpenXmlDocxSerializer.cs` — `ToCell()` method (~line 593)

Currently emits:
```csharp
if (cell.ShadeColor is WordColor shadeColor) { ... }
if (cell.CellBorder is WordBorder cellBorder && cellBorder != WordBorder.None) {
    // single border style for all sides
}
```

Replace the second `if` with per-side logic:
```csharp
if (cell.BorderStyle is WordBorder borderStyle && borderStyle != WordBorder.None)
{
    var tcPr = new DocumentFormat.OpenXml.Wordprocessing.TableCellProperties();
    bool hasAnyBorder = (cell.Borders & WordCellBorderSides.Top) != 0 ||
                        (cell.Borders & WordCellBorderSides.Right) != 0 ||
                        (cell.Borders & WordCellBorderSides.Bottom) != 0 ||
                        (cell.Borders & WordCellBorderSides.Left) != 0;

    if (hasAnyBorder)
    {
        var borderClr = cell.BorderColor?.Hex ?? "000000";
        var szVal = borderStyle == WordBorder.Thick ? 12 : 4;
        var borderVal = borderStyle switch { ... };

        string nsW = "...";
        if ((cell.Borders & WordCellBorderSides.Top) != 0)
            tcPr.InnerXml += $@"<w:cBdr xmlns:w=\"{nsW}\"><w:top ... /></w:cBdr>";
        // etc for Right, Bottom, Left
    }
}
```

### Task 12. Render per-cell borders in QuestPdfExporter

**Files:** `FluentDocx/Serialization/QuestPdfExporter.cs`

When rendering the table grid, if a cell has border properties set, draw those sides
using QuestPDF `DrawLine` or `DrawRect` on the canvas. For cells without explicit
borders, inherit from the parent table's `BorderStyle`.

### Task 13. Update tests (Phase 2)

| Test | What it verifies |
|---|---|
| `Image with rotationDeg=90` — .docx has swapped dimensions in `wp:extent` | OOXML round-trip |
| Image with `rotationDeg=90` — PDF shows rotated image | Visual/size check |
| `Cell with per-cell borders TopOnly` — .docx emits `<w:cBdr>` for top only | XML inspection |
| Cell with all-sided border on PDF | Renders as expected |
| Inherited table border (cell omits BorderStyle) falls back to table default | Cascade behavior |

---

## Files Changed Summary

### Phase 1 (Watermark + PageOrientation)

| File | Change |
|---|---|
| `FluentDocx/Model/WordDocument.cs` | Add `SetWatermark()`, `ClearWatermark()`, `Landscape()`, `Portrait()` methods |
| `FluentDocx/Serialization/QuestPdfExporter.cs` | Wire orientation + watermark rendering |
| `FluentDocx.Tests/Serialization/WatermarkOrientationTests.cs` | **New** — 15–25 tests |
| `README.md` | Add Watermark + PageOrientation to features list |

### Phase 2 (Image Rotation + Per-Cell Borders)

| File | Change |
|---|---|
| `FluentDocx/Model/WordImage.cs` | Add `RotationDeg` property, constructor overload |
| `FluentDocx/Model/WordCell.cs` | Add `BorderStyle`, `BorderColor`, `Borders` (flags), fluent shorthands |
| `FluentDocx/Model/WordCellBorderSides.cs` | **New** — `[Flags] enum` for border sides |
| `FluentDocx/Serialization/OpenXmlDocxSerializer.cs` | Image rotation in drawing part, per-cell border serialization |
| `FluentDocx/Serialization/QuestPdfExporter.cs` | Image rotation canvas transform, per-cell border rendering |
| `FluentDocx.Tests/Serialization/ImageBorderTests.cs` | **New** — 15–25 tests |

---

## Design Decisions

| Decision | Rationale |
|---|---|
| **Watermark + Orientation remain internal Model props** | No getter needed. Only setter via fluent API. Matches existing pattern (e.g. `HeaderContent` is `internal`, only settable via `Header()`). |
| **Image rotation uses property setter, not builder** | Simpler: `img.RotationDeg = 90`. Avoids adding a new builder type (`WordImageBuilder`) to the public API. Builder pattern for complex images could be a v5.1 slice. |
| **Per-cell borders use [Flags] enum + fluent shorthand methods** | Matches the existing `WordBorder` + `WordTable.Borders()` pattern, stays consistent with the library's design philosophy. |
| **Watermark in PDF uses IComponent per-page overlay** | QuestPDF renders `IComponent` once per page — perfect for watermarks that repeat across pages. No need for custom page templates or background rendering hacks. |
| **No new top-level abstractions (no IDocxRenderer, no pluggable PDF engine)** | Keeps scope bounded. The library is not a renderer abstraction — it's a document builder with two concrete serializers. Pluggable renderers belong to v6+. |

---

## Verification Checklist

After each phase:

1. `dotnet build` — 0 errors
2. `dotnet test` — all tests pass (target count: ~320 after Phase 1, ~350 after Phase 2)
3. `dotnet list package --project FluentDocx/FluentDocx.csproj` — only `DocumentFormat.OpenXml` + `QuestPDF`
4. No OpenXml or QuestPDF types leak into public API surface (public methods return only model types)
5. Sample project (`dotnet run --project FluentDocx.Samples`) builds and produces valid output

## Per-Phase Commit & Documentation Discipline

Every phase MUST complete these three actions before the next phase starts:

1. **Commit code changes.** `git add` the modified/new source files, `git commit -m "feat(v5): <short description>"`. One feature per commit — no bundling unrelated changes. Follow conventional commits format (`feat`, `fix`, `docs`). Include Co-Authored-By line in commit messages.

2. **Update README.md.** Every new public API surface requires a matching entry in the Features table and a usage example in the Quick Start section. The README is the user-facing contract — if it's not documented there, the feature doesn't exist. For phase 1: add `SetWatermark(text, color?, size?)`, `ClearWatermark()`, `Landscape()`, `Portrait()` to the features table; add a watermark example to the quick start code block.

3. **Update or extend FluentDocx.Samples project.** Add a sample program demonstrating each new public API method. The samples project must build (`dotnet run --project FluentDocx.Samples`) and produce valid `.docx`/`.pdf` output files that demonstrate the feature. For phase 1: create `WatermarkAndOrientationSample.cs` in the samples project showing `SetWatermark()`, `ClearWatermark()`, `Landscape()`, and `Portrait()` usage chain producing a 2-page PDF with watermark visible on both pages.

4. **Verify test coverage ≥95%.** Run `dotnet test --collect:"Coverage"` — if below 95%, the phase is not complete per the hard rule in `CLAUDE.md`. Add missing tests to reach the threshold before committing.

**Failure condition:** If any of these four steps (commit, README update, sample project, coverage gate) is skipped for a phase, that phase is incomplete and must not be merged or reviewed.
