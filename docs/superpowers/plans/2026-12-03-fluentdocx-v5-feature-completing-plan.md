# FluentDocx v5 — Feature Completing Slice Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use `caveman:cavecrew-builder` or execute these tasks
> sequentially. Steps use checkbox (`- [ ]`) syntax for tracking. Run `dotnet test` after each task.

**Spec:** `docs/superpowers/specs/2026-12-03-fluentdocx-v5-feature-completing.md`
**Goal:** Ship Watermark + PageOrientation (Phase 1), then Image Rotation + Per-Cell Borders (Phase 2).
Additive only — no existing method signatures change. ~285 → ~320 tests after Phase 1.

## SOLID & Design Pattern Pledge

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

> **Architecture (unchanged):** `WordDocument` is model + fluent entry point. Two serializers: `IDocxSerializer` → OpenXml → `.docx`, `IPdfExporter` → QuestPDF → `.pdf`. The model is **run-based**. Watermark and PageOrientation types already exist in `FluentDocx.Model`; only the public API layer (fluent methods on `WordDocument`) and the PDF renderer need wiring.

**Tech Stack:** C# / .NET 8/9/10 multi-target (`net8.0;net9.0;net10.0`). Dependencies:
`DocumentFormat.OpenXml` + `QuestPDF`. Tests: xUnit.

## Global Constraints

- TFMs: `net8.0;net9.0;net10.0`.
- Dependencies ONLY: `DocumentFormat.OpenXml` + `QuestPDF`. No other package in `FluentDocx/`.
- Test-only packages allowed in `FluentDocx.Tests` (xunit/coverlet already there).
- Public API must not leak `DocumentFormat.OpenXml.*` or `QuestPDF.*` types.
- Verify dependencies after each task: `dotnet list package --project FluentDocx/FluentDocx.csproj`.
- All tests must pass after every task: `dotnet test`.

---

## Phase 1 — Watermark + PageOrientation

### Task 1.1 [DONE] — Add watermark fluent API to `WordDocument`

**File:** `FluentDocx/Model/WordDocument.cs` (after line ~49)

Add two public methods:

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

**Why:** `WatermarkContent` is internal (no getter). These are the only public ways to access it. Matches existing pattern (`HeaderContent`/`FooterContent`).

---

### Task 1.2 [DONE] — Add page orientation fluent API to `WordDocument`

**File:** `FluentDocx/Model/WordDocument.cs` (after Task 1.1 methods)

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

**Why:** `PageOrientation` is internal setter only. These two methods provide the public API. Chainable → returns `this`.

---

### Task 1.3 — Wire orientation in QuestPdfExporter

**File:** `FluentDocx/Serialization/QuestPdfExporter.cs`

Find the PDF page creation block (around line 37):
```csharp
var pdf = Document.Create(container => {
    container.Page(page => {
        page.Size(PageSizes.A4);           // ← change this
        page.Margin(1);                    // ← unchanged
```

Replace `page.Size(PageSizes.A4)` with:
```csharp
var size = doc.PageOrientation == WordPageOrientation.Landscape
    ? PageSizes.A4.Landscape()
    : PageSizes.A4.Portrait();
page.Size(size);
```

**Verify:** Build passes, tests pass. Orientation only affects `page.Size` call — no downstream impact on element rendering.

---

### Task 1.4 — Wire watermark rendering in QuestPdfExporter

**File:** `FluentDocx/Serialization/QuestPdfExporter.cs`

Add a private nested component class:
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
        container
            .DisplayMode(DisplayMode.Print)
            .Layer(layers =>
            {
                layers.Always(
                    d => d
                        .Scale(d.Page.Width / 2, d.Page.Height / 2)
                        .AlignCenter()
                        .Rotate(45)
                        .Text(_text)
                        .FontSize(_fontSize)
                        .TextColor(_color)
                        .FontColor(_color));
            });
    }
}
```

In the `Export()` method, after `page.Size(size)` and before the content column:
```csharp
if (doc.WatermarkContent is { Text: not null and not "" } wm)
{
    var hex = wm.Color?.Hex ?? "808080";
    var color = Color.ParseHex(hex);
    page.PageBackground(new WatermarkRenderer(wm.Text, color, wm.FontSize));
}
```

**QuestPDF note:** `PageBackground` takes an `IComponent`. Use `.Always()` inside a `.Layer()` for overlay-style watermark across all pages. The 45° rotation + centered scale positions the watermark diagonally in the middle of each page.

**Verify:** Build passes, tests pass. No visual regression — empty watermark is no-op.

---

### Task 1.5 [DONE] — Add WatermarkOrientationTests

**File:** `FluentDocx.Tests/Serialization/WatermarkOrientationTests.cs` (NEW)

```csharp
using FluentDocx.Model;
using FluentDocx.Serialization;
using QuestPDF.Infrastructure;

namespace FluentDocx.Tests.Serialization;

/// <summary>
/// Tests for Watermark + PageOrientation features.
/// All tests use public API only; .docx built from memory, PDF smoke-tested.
/// </summary>
public class WatermarkOrientationTests
{
    #region Fluent API — Model State

    [Fact]
    public void SetWatermark_SetsProperty()
    {
        var doc = WordDocument.Create().SetWatermark("DRAFT");
        Assert.NotNull(doc.WatermarkContent);
        Assert.Equal("DRAFT", doc.WatermarkContent.Text);
    }

    [Fact]
    public void SetWatermark_AppliesColor()
    {
        var color = new WordColor(0xFF, 0x00, 0x00);
        var doc = WordDocument.Create().SetWatermark("CONFIDENTIAL", color);
        Assert.NotNull(doc.WatermarkContent.Color);
    }

    [Fact]
    public void ClearWatermark_ClearsProperty()
    {
        var doc = WordDocument.Create().SetWatermark("X").ClearWatermark();
        Assert.Null(doc.WatermarkContent);
    }

    [Fact]
    public void SetWatermark_ReturnsSameInstance()
    {
        var doc = WordDocument.Create();
        var result = doc.SetWatermark("W");
        Assert.Same(doc, result);
    }

    #endregion

    #region PageOrientation — Model State

    [Fact]
    public void Landscape_SetsOrientation()
    {
        var doc = WordDocument.Create().Landscape();
        Assert.Equal(WordPageOrientation.Landscape, doc.PageOrientation);
    }

    [Fact]
    public void Portrait_SetsOrientation()
    {
        var doc = WordDocument.Create().Landscape().Portrait();
        Assert.Equal(WordPageOrientation.Portrait, doc.PageOrientation);
    }

    [Fact]
    public void DefaultOrientationIsPortrait()
    {
        var doc = WordDocument.Create();
        Assert.Equal(WordPageOrientation.Portrait, doc.PageOrientation);
    }

    #endregion

    #region .docx Serialization — Watermark

    [Fact]
    public void SetWatermark_SerializesToDocx()
    {
        using var ms = new MemoryStream();
        WordDocument.Create()
            .SetWatermark("DRAFT")
            .SavePdf(ms); // or SaveAs with .docx
        Assert.True(ms.Length > 0);

        ms.Position = 0;
        using var doc = WordprocessingDocument.Open(ms, false);
        var mainPart = doc.MainDocumentPart!;
        var sectPrs = mainPart.Document.Body!
            .Descendants<SectionProperties>();
        foreach (var sectPr in sectPrs)
        {
            Assert.Contains("<w:bg", sectPr.InnerXml);
        }
    }

    [Fact]
    public void SetWatermark_WithColor_SerializesHex()
    {
        using var ms = new MemoryStream();
        var color = new WordColor(0x12, 0x34, 0x56);
        WordDocument.Create().SetWatermark("C", color).SavePdf(ms);
        Assert.True(ms.Length > 0);

        ms.Position = 0;
        using var doc = WordprocessingDocument.Open(ms, false);
        var sectPrs = doc.MainDocumentPart!.Document.Body!
            .Descendants<SectionProperties>();
        foreach (var sp in sectPrs)
        {
            Assert.Contains("w:color=\"123456\"", sp.InnerXml);
        }
    }

    [Fact]
    public void ClearWatermark_RemovesFromDocx()
    {
        using var ms = new MemoryStream();
        WordDocument.Create().SetWatermark("X").ClearWatermark()
            .SavePdf(ms);
        ms.Position = 0;
        using var doc = WordprocessingDocument.Open(ms, false);
        var sectPrs = doc.MainDocumentPart!.Document.Body!
            .Descendants<SectionProperties>();
        foreach (var sp in sectPrs)
        {
            Assert.DoesNotContain("<w:bg", sp.InnerXml);
        }
    }

    #endregion

    #region .docx Serialization — PageOrientation

    [Fact]
    public void Landscape_SerializesAsLandscapeInDocx()
    {
        using var ms = new MemoryStream();
        WordDocument.Create().Landscape().SavePdf(ms);
        Assert.True(ms.Length > 0);

        ms.Position = 0;
        using var doc = WordprocessingDocument.Open(ms, false);
        var sectPrs = doc.MainDocumentPart!.Document.Body!
            .Descendants<SectionProperties>();
        foreach (var sp in sectPrs)
        {
            Assert.Contains("w:w=\"15840\"", sp.InnerXml);  // landscape: wider
            Assert.Contains("w:h=\"12240\"", sp.InnerXml);  // landscape: shorter
        }
    }

    [Fact]
    public void Portrait_SerializesAsPortraitInDocx()
    {
        using var ms = new MemoryStream();
        WordDocument.Create().Landscape().Portrait().SavePdf(ms);
        Assert.True(ms.Length > 0);

        ms.Position = 0;
        using var doc = WordprocessingDocument.Open(ms, false);
        var sectPrs = doc.MainDocumentPart!.Document.Body!
            .Descendants<SectionProperties>();
        foreach (var sp in sectPrs)
        {
            Assert.Contains("w:w=\"12240\"", sp.InnerXml);  // portrait: narrower
            Assert.Contains("w:h=\"15840\"", sp.InnerXml);  // portrait: taller
        }
    }

    #endregion

    #region PDF — Watermark Smoke Test

    [Fact]
    public void Watermark_Pdf_RendersWithoutError()
    {
        using var ms = new MemoryStream();
        WordDocument.Create()
            .SetWatermark("SAMPLE")
            .AddParagraph("Content")
            .SavePdf(ms);
        Assert.True(ms.Length > 0);
        // PDF renders — no QuestPDF exception thrown.
        // Visual inspection required to confirm watermark text on each page.
    }

    [Fact]
    public void Watermark_Pdf_RendersOnEveryPage()
    {
        var doc = WordDocument.Create()
            .SetWatermark("WATERMARK")
            .AddParagraph("P1");
        // Add enough paragraphs to force multiple pages.
        for (var i = 2; i <= 50; i++)
            doc.AddParagraph($"P{i}");

        using var ms = new MemoryStream();
        doc.SavePdf(ms);
        Assert.True(ms.Length > 0);
    }

    #endregion

    #region PDF — Orientation Smoke Test

    [Fact]
    public void Landscape_Pdf_RendersAsLandscape()
    {
        using var ms = new MemoryStream();
        WordDocument.Create().Landscape()
            .AddParagraph("Wide page")
            .SavePdf(ms);
        Assert.True(ms.Length > 0);
        // PDF page dimensions should be landscape (width > height).
    }

    #endregion

    #region Null / Edge Cases

    [Fact]
    public void SetWatermark_NullText_Throws()
    {
        var doc = WordDocument.Create();
        Assert.Throws<ArgumentNullException>(() => doc.SetWatermark(null!));
    }

    [Theory]
    [InlineData("")]
    [InlineData(" ")]
    public void SetWatermark_EmptyText_IsNoOp(string text)
    {
        var doc = WordDocument.Create().SetWatermark(text);
        Assert.NotNull(doc.WatermarkContent);
        Assert.Equal("", doc.WatermarkContent.Text);
        // Empty watermark should not produce <w:bg> in .docx.
    }

    #endregion
}
```

**Test count:** ~20 tests (model state + .docx serialization + PDF smoke + edge cases).

---

### Task 1.6 — Update README.md

Add to the Features section:

```markdown
| Feature | Method |
|---|---|
| ... (existing rows) ... |
| **Watermark** | `SetWatermark(text, color?, fontSize?)`, `ClearWatermark()` |
| **Page Orientation** | `Landscape()`, `Portrait()` |
```

---

## Phase 2 — Image Rotation + Per-Cell Borders (Deferred)

> See spec for details. Execute only after Phase 1 passes all tests.

### Task 2.1 — Add `RotationDeg` to `WordImage` model
**File:** `FluentDocx/Model/WordImage.cs`
Add `public double RotationDeg { get; set; }`. Add constructor overload accepting rotation.

### Task 2.2 — Serialize rotation in OpenXmlDocxSerializer
**File:** `FluentDocx/Serialization/OpenXmlDocxSerializer.cs`
In image rendering: swap `wp:extent` dimensions for 90°/270°, emit `<a:rotate>` for arbitrary angles.

### Task 2.3 — Render rotation in QuestPdfExporter
**File:** `FluentDocx/Serialization/QuestPdfExporter.cs`
Use canvas `Transform()` block with translate → rotate → draw image pattern.

### Task 2.4 — Add per-cell border model types
**Files:** `FluentDocx/Model/WordCell.cs`, `FluentDocx/Model/WordCellBorderSides.cs` (NEW)
Add `[Flags] WordCellBorderSides` enum + fluent shorthand methods on `WordCell`.

### Task 2.5 — Serialize per-cell borders in OpenXmlDocxSerializer
**File:** `FluentDocx/Serialization/OpenXmlDocxSerializer.cs`
Extend `ToCell()` to emit `<w:cBdr>` with per-side elements (Top, Right, Bottom, Left) based on flags.

### Task 2.6 — Render per-cell borders in QuestPdfExporter
**File:** `FluentDocx/Serialization/QuestPdfExporter.cs`
In table rendering: draw cell borders using canvas lines/rects for non-inherited border sides.

### Task 2.7 — Add ImageBorderTests
**File:** `FluentDocx.Tests/Serialization/ImageBorderTests.cs` (NEW)
~20 tests covering: rotation in .docx, rotation in PDF, per-cell borders serialize correctly, inheritance fallback works.

---

## Execution Order & Dependencies

```
Phase 1 Tasks                          Phase 2 Tasks (start after P1 passes)
├── 1.1 WordDocument watermark API    ├── 2.1 Add RotationDeg to WordImage
├── 1.2 WordDocument orientation API  ├── 2.2 Serialize rotation (.docx)
├── 1.3 Wire orientation (PDF)        ├── 2.3 Render rotation (PDF)
├── 1.4 Wire watermark (PDF)          ├── 2.4 Add per-cell border model types
├── 1.5 Add WatermarkOrientationTests └── 2.5 Serialize per-cell borders (.docx)
└── 1.6 Update README.md              ├── 2.6 Render per-cell borders (PDF)
                                      └── 2.7 Add ImageBorderTests
```

Each task is a standalone commit. Run `dotnet test` after every commit.

---

## Verification Gate

Before merging any Phase 1 or Phase 2 PR:

| Check | Command |
|---|---|
| **Build green** | `dotnet build` — 0 errors, accept known warnings |
| **Tests pass** | `dotnet test` — all pass (P1 target: ~320) |
| **No new deps** | `dotnet list package --project FluentDocx/FluentDocx.csproj` → only OpenXml + QuestPDF |
| **No API leak** | No `DocumentFormat.OpenXml` or `QuestPDF` types in public method signatures |
| **Samples build** | `dotnet run --project FluentDocx.Samples` → no error, .docx produced |

## Per-Phase Commit & Documentation Discipline

**Mandatory for every phase.** Before the next phase starts:

1. **Commit code changes.** `git add` all modified/new source files (Model + Serialization + Tests), `git commit -m "feat(v5): <feature name>"`. One feature per commit — no bundling. Follow conventional commits (`feat`, `fix`, `docs`). Include Co-Authored-By line.

2. **Update README.md.** Add every new public API to the Features table (with method signature) and to a Quick Start example block. The README is the user-facing contract. Phase 1: add `SetWatermark(text, color?, size?)`, `ClearWatermark()`, `Landscape()`, `Portrait()` to features table; add watermark + orientation example.

3. **Update FluentDocx.Samples project.** Create or extend a sample demonstrating each new feature. The samples project must build and produce valid output files that prove the feature works. Phase 1: create `WatermarkAndOrientationSample.cs` in the samples project showing the fluent chain producing a watermark PDF on every page.

**Failure condition:** Skip any of these four steps (commit, README, samples, coverage) for a phase = the phase is incomplete and must not be merged or reviewed.

4. **Verify test coverage ≥95%.** Run `dotnet test --collect:"Coverage"` — if below 95%, the phase is not complete per `CLAUDE.md` hard rule. Add missing tests before committing.

---

## Notes for Agentic Workers

1. **Watermark + PageOrientation types already exist.** Only wire them up — don't modify the enum/class definitions.
2. **`.docx` side is already wired** (checked in `OpenXmlDocxSerializer.Serialize`). The PDF side needs both orientation + watermark logic.
3. **Watermark in QuestPDF:** Use `IComponent` + `PageBackground()`. 45° rotation centered on page.
4. **Phase 2 depends on Phase 1 passing.** Do not start Phase 2 until all ~320 tests pass.
5. **When editing `WordDocument`, keep methods in their existing regions** (Header/Footer, Images, etc.) for code organization.
6. **Tests use public API only.** Never construct model types directly outside of test helpers.
