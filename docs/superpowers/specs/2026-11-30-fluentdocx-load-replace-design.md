# FluentDocx — v4.0: Load, Replace on Loaded Docs, Merge Documents

Date : 2026-11-30
Statut : planifié (v4.0)

## SOLID & Design Pattern Pledge — Primary Rule

All v4.0 features must respect these principles. No exceptions:

| Principle | Enforcement in v4.0 |
|---|---|
| **SRP** | `WordDocument` is a model + fluent entry point only. It never parses OOXML or reads .docx streams directly. Parsing logic lives in dedicated loader classes in the Serialization layer. |
| **OCP** | Adding a new parser (e.g. future `.docx` → HTML) requires no changes to existing parsers or the WordDocument model. Loaders are pluggable; `Append()` uses polymorphic `ApplyTo` — adding a new source format only needs a new loader, not edits to merge logic. |
| **LSP** | Any `IDocxLoader` implementation can replace the default `OpenXmlDocxLoader` without changing behavior contracts. Loaders may throw `InvalidOperationException` for unsupported formats; all throw on null input or empty streams. |
| **DIP** | The model layer (`FluentDocx.Model`) depends only on abstractions in `FluentDocx.Serialization`. It never imports `DocumentFormat.OpenXml` types. Parsers are injected via static factories (like existing `Serializers.Docx`/`Pdf`). |
| **ISP** | `IDocxLoader` has exactly two methods: `Load(Stream)` and `ExtractProperties(Stream)`. No bulk-reader interfaces, no unused methods for consumers who only need properties or only need elements. |

### Design Patterns Used

| Pattern | Where | Why |
|---|---|---|
| **Abstract Factory** | `Serializers.Docx` / `Pdf` static props → extend to `Serializers.DocxLoader` (v4) | Consistent with existing v3 architecture; inject factories, not concrete types. |
| **Strategy** | `IDocxLoader` — swap parser implementations | Unit tests use `NoopDocxLoader`; real code uses `OpenXmlDocxLoader`. No if/else on type. |
| **Visitor (existing)** | `Accept(visitor, container)` → `visitor.Visit(element)` | Already wired; used by both serializers and by `Append()` deep-copy. |
| **Chain of Responsibility** | `IDocxLoader` pipeline — extract properties first, then elements, then images | Each stage can succeed/fail independently; early exit on failure is clean. |
| **Facade** | `WordDocument.Load(path)` hides the loader factory + stream + merge logic | Public surface stays simple; internals are pluggable. |
| **Builder (partial)** | `OpenXmlDocxLoader` internally uses element builder to construct `WordParagraph`, `WordTable`, etc. from OOXML chunks | Separates XML parsing from model construction. |

## Gap Analysis — What We Have vs Spec Requirements

### ✅ Already supported (20/36 features)

| Spec Feature | FluentDocx Equivalent |
|---|---|
| Paragraphs with formatting | `WordParagraph` (Text, Bold, Italic, FontSize, FontName, Alignment, SpacingBefore/After) |
| Multi-run paragraphs | `WordRun`, `WordRunBuilder` — per-span formatting |
| Headings (levels 1–9) | `AddHeading(text, level)` |
| Tables with borders/shading | `WordTable` / `WordRow` / `WordCell` (col-span, repeat header, shading, widths) |
| Inline images | `AddImage(path)`, `AddImage(bytes, format)` — PNG, JPEG, GIF, BMP, WebP |
| Lists (bullets & numbered) | `AddBullet()`, `AddNumber()` |
| Named styles | `Style("Highlight", s => { ... })` + `p.StyleName = "..."` |
| Hyperlinks | `AddHyperlink(text, url)` |
| Header/footer with PAGE/NUMPAGES | `Header(h => h.AlignCenter().Text(...).PageNumber())`, `Footer(...)` |
| Section breaks | `AddSection()` — page break |
| Document properties / metadata | `Properties(p => p.Author = "...", ...)` |
| Template token replace | `Replace(key, value)` — handles fragmented runs |
| Multi-document merge from data | `Merge<T>(records, fill, outputPath, ext)` — mail-merge style |
| PDF export | `SavePdf()`, `IPdfExporter` via QuestPDF |

### ⚠️ Partial — need architecture to close (3/36)

| Spec Feature | FluentDocx Reality | Architecture Required |
|---|---|---|
| Document assembly / merge .docx files | `Merge<T>()` does templated mail-merge. No file-to-file concatenation. | `IDocxLoader` strategy + `Append()` using polymorphic `ApplyTo`. SRP-compliant loader layer. |
| .NET 10 targeting | Multi-targets net8/9/10 ✓, uses DocumentFormat.OpenXml + QuestPDF — not raw ZipArchive. | Architecture note: use DocumentFormat.OpenXml for reading too (consistent). |
| Redact / strip sensitive text | `Replace()` can overwrite but no "redact" mode. | Strategy pattern on `IDocxRedactor` with concrete selectors; inject into WordDocument's `Redact()`. |

### ❌ Out of scope for v4.0 (13/36)

Comments, footnotes/endnotes, RTL text, style inheritance chain, widow/orphan control, floating frames, nested tables, OMML math, legacy .doc binary, font fallback per platform, full Word-identical PDF rendering, watermarking, document protection — all defer. Rationale: conflicts with clean subset goal or requires heavy external dependencies.

## v4.0 Architecture

### File Structure After v4.0

```
FluentDocx/
├── Model/
│   ├── WordDocument.cs          (adds Load(path), Load(stream), Append(other), Redact(selector))
│   └── [existing model files — no changes]
├── Serialization/
│   ├── IDocxLoader.cs           (NEW — abstraction for reading .docx)
│   ├── OpenXmlDocxLoader.cs     (NEW — DocumentFormat.OpenXml implementation)
│   ├── Serializers.cs           (MODIFIED — adds DocxLoader factory property)
│   ├── IDocxSerializer.cs       (no change)
│   ├── IPdfExporter.cs          (no change)
│   ├── OpenXmlDocxSerializer.cs (no change)
│   └── QuestPdfExporter.cs      (no change)
├── Template/
│   [unchanged]
└── Internal/
    [existing internal files — no changes unless needed]
```

### New Type: `IDocxLoader` (Serialization Layer)

```csharp
namespace FluentDocx.Serialization;

/// <summary>
/// Reads an existing .docx stream and extracts its model.
/// Depends on DocumentFormat.OpenXml only in the concrete implementation.
/// </summary>
public interface IDocxLoader
{
    /// <summary>Load all elements from a .docx stream into WordDocument.</summary>
    void Load(WordDocument target, Stream source);

    /// <summary>Extract document properties without loading full elements.</summary>
    WordProperties ExtractProperties(Stream source);
}
```

**Why two methods, not one?** ISP compliance. Sometimes consumers only need metadata (inspect a template's author before deciding to fill it). `ExtractProperties` avoids opening the full zip when only headers are needed.

### New Type: `OpenXmlDocxLoader` (Serialization Layer)

Located in `FluentDocx.Serialization`. Uses `DocumentFormat.OpenXml` internally. This is where parsing logic lives — NOT in `WordDocument`.

```csharp
namespace FluentDocx.Serialization;

/// <summary>
/// Reads .docx via DocumentFormat.OpenXml. Implementation of IDocxLoader.
/// </summary>
public sealed class OpenXmlDocxLoader : IDocxLoader
{
    public void Load(WordDocument target, Stream source);
    public WordProperties ExtractProperties(Stream source);
}
```

**What it parses:**
- Paragraphs → `WordParagraph` (Text, Bold, Italic, FontSize, FontName, Alignment, SpacingBefore/After, StyleName)
- Headings → `WordParagraph` with HeadingLevel set
- Tables → `WordTable` with rows, cells, formatting (defer nested/merged cells)
- Images → `WordImage` from media parts
- Hyperlinks → `WordHyperlink`
- Lists → `WordListItem` (bullet/numbered detection via style or numbering XML)
- Header/footer parts → stored on `WordDocument.HeaderContent`/`FooterContent`

**What it defers:**
- Comments, footnotes, endnotes
- Complex table merging (col-span > 1 already supported, cell nesting not)
- Style inheritance resolution (reads style IDs but doesn't resolve chain)

### New Type: `WordDocumentRedactor` (Strategy)

For the Redact feature — a separate strategy class rather than baking selector logic into WordDocument.

```csharp
namespace FluentDocx.Serialization;

/// <summary>
/// Strategy interface for text redaction/masking on loaded documents.
/// </summary>
public interface IDocxRedactor
{
    void Redact(WordDocument document, Func<string, bool> selector);
}
```

Concrete implementations:
- `ExactMatchRedactor` — matches exact string equality
- `RegexRedactor` — matches via System.Text.RegularExpressions
- `ContainsRedactor` — matches if text contains selector substring

### Updated Type: `WordDocument` (Model Layer — No OpenXML Dependency)

```csharp
// FluentDocx.Model — NO DocumentFormat.OpenXml using statement

public sealed class WordDocument : IDisposable
{
    // ... existing code unchanged ...

    #region Load from existing .docx

    /// <summary>Load an existing .docx file into a new WordDocument.</summary>
    public static WordDocument Load(string path)
    {
        var loader = Serializers.DocxLoader();  // factory, not concrete type
        using var stream = File.OpenRead(path);
        loader.Load(this, stream);
        return this;
    }

    /// <summary>Load from a stream.</summary>
    public static WordDocument Load(Stream source) { ... }

    #endregion

    #region Document assembly

    /// <summary>Append all elements from another WordDocument into this one.</summary>
    public void Append(WordDocument other)
    {
        ArgumentNullException.ThrowIfNull(other);
        foreach (var element in other.Elements)
            element.ApplyTo(this);  // polymorphic, no switch
    }

    /// <summary>Static convenience: load + append all in one call.</summary>
    public static WordDocument Merge(params string[] paths) { ... }

    #endregion

    #region Redaction (on loaded docs)

    /// <summary>Redact paragraph text matching selector on loaded documents.</summary>
    public WordDocument Redact(Func<string, bool> selector)
    {
        // Delegate to strategy; don't implement selector logic here.
        var redactor = Serializers.Redactor();  // factory injection point
        redactor.Redact(this, selector);
        return this;
    }

    #endregion
}
```

**Critical constraint:** `WordDocument.Load()` calls `Serializers.DocxLoader()` — a factory property on `Serializers` (like existing `Docx`/`Pdf`). This keeps the model layer dependent on abstractions, not concrete OpenXml types. The parser is injected; it doesn't parse inside WordDocument itself.

### Updated Type: `Serializers.cs` (Serialization Layer)

```csharp
namespace FluentDocx.Serialization;

public static class Serializers
{
    // Existing
    public static Func<IDocxSerializer> Docx { get; set; } = () => new OpenXmlDocxSerializer();
    public static Func<IPdfExporter> Pdf { get; set; } = () => new QuestPdfExporter();

    // v4 additions
    public static Func<IDocxLoader> DocxLoader { get; set; } = () => new OpenXmlDocxLoader();
    public static Func<IDocxRedactor> Redactor { get; set; } = () => new RegexRedactor();
}
```

Same pattern as existing `Docx`/`Pdf` — static `Func<>` properties default to concrete implementations, swappable by library consumers for testing or alternative parsers.

## v4.0 Slice 1 — Implementation Plan (Ordered by Dependency)

### Phase 1: `IDocxLoader` Abstraction + `Load(string)`

**Scope:** Paragraphs and headings only. No tables, images, hyperlinks yet.

| Step | File | Action |
|---|---|---|
| 1 | `Serialization/IDocxLoader.cs` | Create interface with `Load(WordDocument, Stream)` + `ExtractProperties(Stream)`. |
| 2 | `Serialization/OpenXmlDocxLoader.cs` | Implement using DocumentFormat.OpenXml. Parse `<w:p>` → `WordParagraph`, `<w:tbl>` → `WordTable`. |
| 3 | `FluentDocx/Model/WordDocument.cs` | Add static `Load(string path)` that calls `Serializers.DocxLoader()`. |
| 4 | Tests | `OpenXmlDocxLoaderTest` — load a hand-crafted .docx, verify paragraph count + text + formatting flags. |
| 5 | Tests | `WordDocumentTests.Load_Paragraph_LoadsElements` — end-to-end: create docx (via loader), call Load(), verify elements. |

**Parser internals (OpenXmlDocxLoader):**
- Use `DocumentFormat.OpenXml.Wordprocessing` types directly.
- Walk `MainDocumentPart?.Document?.Body?.Children()` for paragraphs, tables, lists, images, hyperlinks.
- Each element parser extracts properties into FluentDocx model types (`WordParagraph`, `WordTable`, etc.) and calls `target.AddElement()`.
- Property parsing reads from `PackageProperties` on the outer `WordprocessingDocument`.

**Risk:** Parsing complex .docx structures crashes. Mitigation: wrap each element parser in try/catch; produce best-effort partial load. Document that loaded documents are "best effort" for complex templates.

### Phase 2: Tables, Images, Hyperlinks, Lists Loaders

| Step | File | Action |
|---|---|---|
| 1 | `OpenXmlDocxLoader.cs` | Add table parser (`<w:tbl>` → `WordTable`). Handle simple ragged rows; defer col-span > 1 merging. |
| 2 | `OpenXmlDocxLoader.cs` | Add image parser — extract bytes from `ImagePart` into `WordImage`. |
| 3 | `OpenXmlDocxLoader.cs` | Add hyperlink parser — read `HyperlinkRun` + `Relationship` → `WordHyperlink`. |
| 4 | `OpenXmlDocxLoader.cs` | Add list parser — detect bullets/numbered from numbering XML or style IDs. |
| 5 | Tests | Round-trip: load docx with tables/images/hyperlinks/lists → save as new .docx → verify content. |

### Phase 3: Properties Extraction + `ExtractProperties(Stream)`

| Step | File | Action |
|---|---|---|
| 1 | `OpenXmlDocxLoader.cs` | Implement `ExtractProperties(Stream)` — read `PackageProperties`. |
| 2 | Tests | Load → `ExtractProperties` → verify Author, Title, Subject match expected. |

### Phase 4: `Append()` + `Merge(params string[])`

| Step | File | Action |
|---|---|---|
| 1 | `WordDocument.cs` | Add `Append(WordDocument other)` — uses polymorphic `ApplyTo`. No new types, no OpenXML deps. |
| 2 | `WordDocument.cs` | Add static `Merge(params string[])` — loads each path via `Load()`, calls first.Append(others). |
| 3 | Tests | Merge two .docx files → verify element count = sum of both. Round-trip: load + append → save → load again → same elements. |

### Phase 5: Redact Strategy + `Redact(Func<string, bool>)`

| Step | File | Action |
|---|---|---|
| 1 | `Serialization/IDocxRedactor.cs` | Create interface. |
| 2 | `Serialization/RegexRedactor.cs` | Implement — finds paragraph text matching selector, replaces with empty or mask pattern. |
| 3 | `Serializers.cs` | Add `Redactor` static factory prop → defaults to `RegexRedactor`. |
| 4 | `WordDocument.cs` | Add `Redact(Func<string, bool>)` method — delegates to injected redactor. |
| 5 | Tests | Load docx with "CONFIDENTIAL" → Redact(x => x == "CONFIDENTIAL") → verify text is empty/masked. |

### Phase 6: Integration + Documentation

| Step | File | Action |
|---|---|---|
| 1 | `README.md` | Add Load, Merge, Redact examples to API reference. |
| 2 | `FluentDocx.Samples/Program.cs` | Add samples for Load(), Append(), Merge(), Redact(). |
| 3 | All tests pass → verify build still green on net8/9/10. |

## Constraints (unchanged from v1)

- No paid packages. Only `DocumentFormat.OpenXml` + `QuestPDF`.
- No Microsoft Office dependency.
- Cross-platform (Win/mac/Linux).
- Public API never leaks OpenXML types.
- Load-only — we read .docx and produce new files via Save(). No "edit in place".

## Risks & Mitigations

| Risk | Severity | Mitigation |
|---|---|---|
| Complex .docx crashes parser (nested tables, merged cells) | High | Per-element try/catch; log warnings; produce best-effort partial load. Document limits. |
| Large files consume too much memory | Medium | `Load(Stream)` supports streaming; use buffered reads. |
| Style inheritance broken after load → save round-trip | Low-Medium | Read style IDs but don't resolve chain. Serialize as-is. Document that complex styles may not round-trip. |
| Image parts missing or corrupted | Low | Check existence before extraction; skip silently. |

## Testing Strategy

- **Unit tests**: Hand-crafted .docx files with known content → load → verify element count, text, formatting flags. Use `DocumentFormat.OpenXml` for test file creation (create test docx programmatically).
- **Integration tests**: Load → Replace → Save round-trip. Verify output opens in Word.
- **Edge case tests**: Empty .docx, malformed XML (fail gracefully), password-protected (throw), images with no media part (skip silently).
- **PDF export tests**: Load .docx → SavePdf() → verify PDF renders correctly.
- **Interface tests**: Swap `Serializers.DocxLoader` with a test implementation (returns fake elements). Verify WordDocument behavior doesn't change.

## Delivery Order

1. **Phase 1** (Load paragraphs + headings) — Foundation for everything else.
2. **Phase 2** (Tables, images, hyperlinks, lists) — Expand model coverage.
3. **Phase 3** (Properties extraction) — Metadata support.
4. **Phase 4** (Append + Merge) — Document assembly.
5. **Phase 5** (Redact strategy) — Text masking for loaded docs.
6. **Phase 6** (Integration + docs) — README, samples, all tests passing.

Estimated complexity: **medium** (5–7 days). Architecture-first: `IDocxLoader` interface is Day 1 work that enables all later phases without breaking existing code.

## What This Enables

- Template replacement on **real Word templates** (contracts, forms, reports generated by external systems).
- Document assembly / concatenation from multiple .docx sources.
- Sensitive content redaction in pre-existing .docx files.
- Bridge between "create from scratch" and "modify what exists" — covering the full document lifecycle without Microsoft Office.
