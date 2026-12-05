# FluentDocx — Feature Specification

## 1. Vision & Scope

**FluentDocx** is a **100% independent C# document engineering library** targeting **.NET 8/9/10** with **C# latest stable**, written without wrapping Microsoft Office or Word interop. It provides:

1. **Word `.docx` Engine (`FluentDocx`):** ECMA-376 / ISO/IEC 29500 (WordprocessingML) support with a fluent API for sections, paragraphs, runs, tables, lists, headers/footers, styles, themes, and images — plus PDF export via QuestPDF.
2. **CV/Resume Generator (`FluentDocx.CvStudio`):** High-level builder & styling system for modern CV/resume templates (sidebars, headers, avatars, skill/language widgets, timelines, themes).
3. **Template Engine (`FluentDocx.Template`):** Placeholder-based mail-merge with loops, conditionals, and content controls for dynamic document generation.

---

## 2. Runtime & Engineering Standards

* **Target & Compiler Settings:**
  * Target `net8.0`, `net9.0`, `net10.0` (LTS) with **latest stable C#**.
  * Enable `<Nullable>enable</Nullable>`, `<ImplicitUsings>enable</ImplicitUsings>`, `<TreatWarningsAsErrors>true</TreatWarningsAsErrors>`.

* **Dependencies:**
  * `DocumentFormat.OpenXml` (MIT) — for `.docx` reading/writing.
  * `QuestPDF` (community license) — for PDF export.
  * No other external dependencies.

* **Stream-First & Async Design:**
  * Accept and return `Stream`s; expose `*Async(CancellationToken ct = default)` on I/O boundaries.
  * Avoid loading large files into memory when streaming suffices.

* **Safety & Recovery:**
  * Support `ParseMode.Strict` and `ParseMode.Lenient` for loading broken `.docx` files.
  * Use structured exceptions (`DocFormatException`, `DocSecurityException`) where appropriate.

---

## 3. Solution & Assembly Architecture

| Assembly | Purpose | Key Public Types |
| --- | --- | --- |
| **`FluentDocx`** | Core Word `.docx` engine + PDF export. Fluent API for document construction. | `WordDocument`, `WordParagraph`, `WordTable`, `WordCell`, `WordRow`, `WordImage`, `WordStyle`, `WordRun`, `WordRunBuilder` |
| **`FluentDocx.CvStudio`** | CV/resume generator with fluent builder, themes, layouts, and proficiency indicators. | `FluentCvBuilder`, `CvDataModel`, `CvTheme`, `CvLayoutPreset`, `CvTemplateEngine` |
| **`FluentDocx.Template`** | Template/mail-merge engine with placeholders, loops, and conditionals. | `DocxTemplateEngine`, `TemplateSchema` |
| **`FluentDocx.Tests`** | Unit/integration tests for core library. | — |
| **`FluentDocx.CvStudio.Tests`** | Unit/integration tests for CV Studio. | — |
| **`FluentDocx.Samples`** | Sample applications demonstrating usage. | — |

---

## 4. Core Library (`FluentDocx`) — Feature Specification

### 4.1 OOXML Package & Document Object Model

* **Package & Relationship Management:** Read/write `[Content_Types].xml`, `_rels/.rels`, part `.rels`, core/extended/custom properties, styles (`styles.xml`), themes (`theme1.xml`), numbering (`numbering.xml`), comments, footnotes/endnotes, headers/footers, and media parts while preserving untouched parts.
* **Sections, Paragraphs & Runs:** Configure page size, margins, orientation (`Portrait`/`Landscape`), multi-column sections, first-page/odd/even headers and footers, dynamic fields (`PAGE`, `NUMPAGES`, `DATE`), paragraph spacing/alignment/indentation, and run formatting (font, size, bold, italic, underline, strike, color, highlight, letter spacing).
* **Tables & Lists:** Build and edit tables with merged cells (`gridSpan`, `vMerge`), cell shading, borders, padding, repeating header rows, and fixed/auto column widths; manage multi-level bulleted and numbered lists.
* **Images:** Inline images from file path or raw bytes with configurable width/height in points.
* **Watermarks:** Document-wide text watermark with configurable color, font size, and rotation.

### 4.2 Template & Mail-Merge Engine

* **Tags, Loops, Conditionals & Content Controls:** Bind scalar values (`{{Name}}`), repeating collections (`{{#Experiences}}...{{/Experiences}}`), conditional blocks (`{{#if ShowSummary}}...{{/if}}`), and Word Content Controls (`w:sdt`) across body, tables, headers, and footers.
* **Rich Content Injection:** Inject dynamic images, structured items into templates, and inspect templates to extract a `TemplateSchema`.

### 4.3 PDF Export

* **DOCX → PDF:** Render sections, sidebars, tables, typography, and images into PDF pages via QuestPDF.
* **Font mapping/substitution** for cross-platform container compatibility.

---

## 5. CV Studio (`FluentDocx.CvStudio`) — Feature Specification

Designed specifically for resume/CV templates:

### 5.1 Layout Archetypes

* **Reference Template ("Modern Professional"):** Two-column asymmetric split (35% left sidebar + 65% main column), black icon circles with white symbols, thin divider lines, clean white background.
* **Executive:** Centered name banner, left sidebar, right main column.
* **Sidebar Left:** Name/contact in left sidebar, content on right.
* **Sidebar Right:** Name/contact top-left banner, skills/languages in right column.
* **Compact:** Slim sidebar, single-line experience items, smaller font.
* **Classic:** Traditional two-column academic layout, no sidebar shading.

### 5.2 Visual & Structural CV Components

* **Header & Profile Blocks:** Name (large, bold, uppercase), role/headline, elevator pitch/summary, and contact rows.
* **Avatar / Portrait Support:** Embed user photos with configurable size and fit modes (Cover, Contain, Fill).
* **Skill & Language Indicators:** Proficiency bars (table-based proportional fill), dot ratings (5-cell row), and pill tags (shaded background labels).
* **Experience, Education & Timeline Blocks:** Role/degree titles, organization/institution, location, date ranges, bullet achievements, and optional vertical timeline markers.

### 5.3 Theme & Palette System

Six built-in themes with full color/font definitions:

| Theme | Primary | Secondary | SidebarBg | HeadingFont | BodyFont |
|-------|---------|-----------|-----------|-------------|----------|
| `Navy()` | `#1B365D` | `#2E5F8A` | `#F0F2F5` | Garamond | Calibri |
| `Charcoal()` | `#2D2D2D` | `#555555` | `#FAFAFA` | Merriweather | Lato |
| `SageTeal()` | `#2B6B6E` | `#5DAE9F` | `#F4F8F7` | Playfair Display | Open Sans |
| `CoralTerracotta()` | `#C75B39` | `#E8956A` | `#FFF5F0` | Lora | Roboto |
| `ExecutiveBlue()` | `#0D47A1` | `#4285F4` | `#E8F0FE` | Georgia | Arial |
| `Minimalist()` | `#000000` | `#CCCCCC` | `#FFFFFF` | Courier New | Times New Roman |
| `ReferenceTemplate()` | `#000000` | `#AAAAAA` | `#FFFFFF` | Inter | Inter |

Custom themes via `CvThemes.Custom(...)`.

### 5.4 Fluent Builder API

```csharp
// One-liner render
var doc = CvTemplateEngine.RenderAsDocument(data);

// Fluent builder for customization
var doc = FluentCvBuilder.For(data)
    .Layout(CvLayoutPreset.ReferenceTemplate)
    .Theme(CvThemes.Navy())
    .Density(CvSpacing.Standard)
    .WithAvatar("photo.jpg", CvAvatarFit.Cover)
    .Build();
```

### 5.5 Data Model

`CvDataModel` POCO with strongly typed properties for all CV sections: profile (name, title, summary, avatar), contacts, experiences, education, skill categories with proficiency ratings, languages, projects, and certifications.

---

## 6. Phased Implementation Roadmap

1. **Phase 1 — Core Library:** `FluentDocx` (OOXML package reader/writer, paragraphs, tables, images, styles, headers/footers, PDF export via QuestPDF). ✅ Done
2. **Phase 2 — Template Engine:** `FluentDocx.Template` (placeholders, loops, conditionals, content controls). ✅ Done
3. **Phase 3 — CV Studio:** `FluentDocx.CvStudio` (reference template layout, themes, fluent builder, proficiency indicators, timeline markers, avatar support). 🔄 In Progress
4. **Phase 4 — Advanced Features:** `.docx` merge/split, tracked changes, find/replace, document comparison.
