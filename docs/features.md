Here is the **consolidated maximum specification** combining everything from the previous specs—`PdfForge` (free/paid PDF SDK features + iLovePDF workflows), `DocxForge` (free/paid Word `.docx` SDK features + modern CV/resume layout & templating for designs like the image), and their bidirectional bridge—built for **C# on .NET 10 (`net10.0`) with C# 14**.

---

# Maximum Master Specification: `DocForge` (`PdfForge` + `DocxForge`) — .NET 10 / C# 14

## 1. Vision & Scope

`DocForge` is a **100% independent C# document engineering suite** targeting **`.NET 10` (`net10.0`)** and **C# 14**, written without wrapping third-party PDF or Word SDKs. It combines:

1. **PDF Engine (`PdfForge`):** ISO 32000-2 (PDF 2.0) + PDF 1.4–1.7 support covering enterprise SDK features and everyday iLovePDF-style operations.
2. **Word `.docx` Engine (`DocxForge`):** ECMA-376 / ISO/IEC 29500 (WordprocessingML) support covering open-source/commercial Word SDK capabilities plus **modern CV/resume templates** (two-column/asymmetric splits, color-blocked sidebars/headers, avatars/portraits, timelines, skill/language indicators, and theme switching).
3. **Bidirectional Bridge (`DocForge.Bridge`):** `DOCX ↔ PDF`, `DOCX/PDF → Markdown/HTML/Images`, and clean extension contracts for external/paid engines (OCR, Office formats, browser HTML/CSS, AI).

---

## 2. Runtime, Language & `.NET 10` Engineering Standards

* **Target & Compiler Settings:**
* Target `net10.0` (LTS) with **C# 14**.
* Enable `<Nullable>enable</Nullable>`, `<ImplicitUsings>enable</ImplicitUsings>`, `<TreatWarningsAsErrors>true</TreatWarningsAsErrors>`, and Roslyn analyzers across all projects.


* **Modern C# 14 & High-Performance I/O:**
* Use `Span<byte>`, `ReadOnlySpan<byte>`, `ArrayPool<byte>`, and `System.IO.Pipelines` (`PipeReader`) in hot PDF tokenization, decompression, and object parsing paths.
* Use `System.IO.Compression.ZipArchive` paired with streaming `XmlReader` / `XmlWriter` and targeted XML DOM models for `.docx` packages.
* Adopt C# 14 capabilities cleanly where beneficial (extension members, `field`-backed properties with validation/lazy loading, `ReadOnlySpan<T>` / `Span<T>` conversions).


* **Stream-First & Async Design:**
* Accept and return `Stream`s; expose `*Async(CancellationToken ct = default)` on I/O and conversion boundaries, while keeping pure in-memory graph/layout builders explicit.
* Avoid loading multi-hundred-megabyte files into `byte[]` when streaming or pooling suffices.


* **Safety, Limits & Recovery:**
* Support `ParseMode.Strict` and `ParseMode.Lenient` (recovering broken PDF `xref` tables/streams or minor OOXML relationship anomalies).
* Enforce configurable resource caps (max archive expansion/decompression ratio against zip/deflate bombs, max recursion depth, max object/node counts, and safe XML parsing with XXE disabled).
* Use structured exceptions (`DocFormatException`, `DocSecurityException`, `DocUnsupportedFeatureException`, `DocTemplateException`) and `DocResult<T>` where non-throwing results are preferred.



---

## 3. Solution & Assembly Architecture

| Assembly | Purpose | Key Public Types |
| --- | --- | --- |
| **`DocForge.Abstractions`** | Shared interfaces, options records, result/exception types, and external OCR/Office/HTML/AI hooks. | `IPdfService`, `IDocxService`, `IDocumentConverter`, `IOcrEngine`, `IDocumentAiProcessor`, `DocResult<T>` |
| **`PdfForge.Core`** | COS lexer/parser, indirect objects, classic/`xref`/object streams, stream filters, incremental & full writer, optimizer, repairer. | `PdfDocument`, `PdfOptimizer`, `PdfRepairer`, `CompressionPreset`, `ParseOptions` |
| **`PdfForge.Pages`** | Page tree traversal, merge, split, extract/delete/reorder/rotate/crop, watermarks, page numbering, annotations, outlines, attachments. | `PdfMerger`, `PdfSplitter`, `PdfPageEditor`, `PdfStamper`, `MergeOptions`, `SplitOptions` |
| **`PdfForge.FormsAndRedaction`** | AcroForm inspection/creation/filling/flattening and permanent content redaction. | `PdfFormEngine`, `FormField`, `PdfRedactor`, `RedactionRegion` |
| **`PdfForge.TextAndDiff`** | Content stream interpreter, coordinate text/image/attachment extraction, Markdown export, and PDF-to-PDF diffing. | `PdfTextExtractor`, `PdfMarkdownExporter`, `PdfComparer`, `DiffReport` |
| **`PdfForge.Security`** | AES-128/AES-256 encryption/decryption (unlock), permission flags, and CMS/PKCS#7 digital signatures. | `PdfEncryptor`, `PdfDecryptor`, `PdfSigner`, `PdfPermissions` |
| **`PdfForge.Layout`** | Fluent/declarative flow layout engine (blocks, tables, headers/footers, pagination) + `PDF/A` compliance helpers. | `DocumentLayout`, `TableBuilder`, `ArchivalProfile` |
| **`DocxForge.Core`** | OOXML ZIP package reader/writer, content types, relationships, sections, paragraphs, runs, styles, themes, tables, lists, headers/footers, media. | `DocxDocument`, `DocxSection`, `DocxParagraph`, `DocxRun`, `DocxTable`, `DocxStyle` |
| **`DocxForge.Templates`** | Template/mail-merge engine (placeholders, loops, conditionals, content controls, dynamic tables, schema inspection) + CV data binding. | `DocxTemplateEngine`, `TemplateSchema`, `CvDataModel` |
| **`DocxForge.CvStudio`** | High-level builder & styling system for modern CV/resume templates (sidebars, headers, avatars, skill bars/dots, timelines, themes). | `CvTemplateBuilder`, `CvTheme`, `CvLayoutPreset`, `CvSectionBlock` |
| **`DocxForge.ReviewAndSecurity`** | Tracked changes (`w:ins`/`w:del`), comments, cross-run find/replace/redact, metadata/revision scrubbing, `.docx` diffing, protection & signatures. | `DocxRevisionManager`, `DocxComparer`, `DocxRedactor`, `DocxProtector` |
| **`DocForge.Bridge`** | Bidirectional converters: **`DOCX → PDF`**, **`PDF → DOCX`**, **`DOCX/PDF → Markdown/HTML/Images`**, and external converter fallbacks. | `DocxToPdfRenderer`, `PdfToDocxConverter`, `MarkdownExporter`, `PreviewImageRenderer` |

---

## 4. Full Feature Specification — Part A: PDF (`PdfForge`)

### A1. Organize & Page Manipulation

* **Merge PDFs:** Combine multiple PDFs in custom order; normalize mixed page sizes/orientations; remap indirect object numbers; deduplicate shared resources (fonts, images, ICC profiles); merge bookmarks/outlines and remap destinations; resolve duplicate AcroForm field names; insert or interleave pages (e.g., odd/even scan reconstruction).
* **Split PDFs:**
* Split by page ranges (e.g., `"1-3, 5, 8-end"`), either outputting **one PDF per range** or **merging selected ranges into a single output PDF**.
* Split into **fixed `N`-page chunks** or **single pages** (streamed via `IAsyncEnumerable<Stream>`).
* Split by **target byte size** (staying under a configured file size limit), **top-level bookmarks**, or **blank pages**.


* **Page Editing:** Extract, delete, reorder, rotate (`0°`, `90°`, `180°`, `270°`, relative or absolute), and crop (`MediaBox`, `CropBox`, `TrimBox`, `BleedBox`, `ArtBox`) on target pages while pruning unreferenced orphan resources.

### A2. Compression, Repair, Stamping & Editing

* **Compress / Optimize (`CompressionPreset`):**
* `Low`: Lossless stream recompression (`FlateDecode`), resource deduplication, and orphan object removal without altering pixel data.
* `Recommended`: Balanced stream and image optimization preserving visual clarity.
* `Extreme`: Aggressive size reduction via image downsampling/re-encoding and removal of non-essential metadata/unused structures.


* **Repair Damaged PDFs:** Rebuild broken cross-reference tables/streams and salvage readable pages/objects from truncated or out-of-order PDFs.
* **Watermarks & Page Numbers:** Stamp text or image watermarks (custom font, size, color, opacity, rotation, tiling, alignment) and dynamic page numbering (`Page {page} of {total}`, Bates numbering) across selected page ranges.
* **Page Editing & Annotations:** Add text runs, images, vector paths/shapes, hyperlinks, sticky notes/annotations, document outlines (bookmarks), and embedded file attachments.

### A3. Security, Forms & True Redaction

* **Protect & Unlock:** Encrypt PDFs with user/owner passwords and permission flags (print, copy, modify, annotate, assemble); unlock password-protected PDFs with valid credentials.
* **Digital Signatures:** Allocate signature fields/byte ranges and embed CMS/PKCS#7 signatures using `X509Certificate2` and `System.Security.Cryptography.Pkcs`.
* **AcroForms:** Inspect, create, populate, validate, and flatten text fields, checkboxes, radio buttons, list/combo boxes, and signature fields.
* **True Redaction:** Permanently strip underlying text characters, vector paths, and affected image regions inside marked redaction boxes (never just draw a visual rectangle over hidden data).

### A4. Extraction, Comparison, Archival & Conversions

* **Extract Content:** Extract positioned text runs/lines/blocks with reading order, embedded images, and file attachments.
* **PDF → Markdown:** Structure-aware conversion preserving headings, paragraphs, lists, tables, and links.
* **Compare PDFs:** Page-by-page comparison reporting text diffs, added/removed/moved elements, and visual differences.
* **PDF/A Archival:** Embed required metadata, fonts, and color profile rules for archival compliance.
* **Images ↔ PDF:** Create multi-page PDFs from JPEG/PNG/TIFF images and render/extract raster images from PDF pages.

---

## 5. Full Feature Specification — Part B: Word `.docx` (`DocxForge`)

### B1. OOXML Package & Document Object Model (`DocxForge.Core`)

* **Package & Relationship Management:** Read/write `[Content_Types].xml`, `_rels/.rels`, part `.rels`, core/extended/custom properties, styles (`styles.xml`), themes (`theme1.xml`), numbering (`numbering.xml`), comments (`comments.xml`), footnotes/endnotes, headers/footers, and media/font parts while preserving untouched parts.
* **Sections, Paragraphs & Runs:** Configure page size, margins, orientation (`Portrait`/`Landscape`), multi-column sections (`w:cols`), first-page/odd/even headers and footers, dynamic fields (`PAGE`, `NUMPAGES`, `DATE`), paragraph spacing/alignment/indentation/tab stops/pagination flags (`keepNext`, `keepLines`, `pageBreakBefore`), and run formatting (font, size, bold, italic, underline, strike, color, highlight, letter spacing, horizontal scaling).
* **Tables & Lists:** Build and edit tables with merged cells (`gridSpan`, `vMerge`), cell shading, borders, padding, repeating header rows, and fixed/auto column widths; manage multi-level bulleted and numbered lists.
* **Merge & Split `.docx`:** Merge multiple `.docx` documents while remapping style IDs, numbering IDs (`abstractNumId`/`numId`), relationship IDs, and headers/footers; split `.docx` files by section breaks or heading levels.

### B2. Template & Mail-Merge Engine (`DocxForge.Templates`)

* **Tags, Loops, Conditionals & Content Controls:** Bind scalar values (`{{Name}}`), repeating collections (`{{#Experiences}}...{{/Experiences}}`), conditional blocks (`{{#if ShowSummary}}...{{/if}}`), formatters, and Word Content Controls (`w:sdt`) across body, tables, headers, and footers without breaking run styling.
* **Rich Content Injection:** Inject dynamic images, Markdown snippets, or structured items into templates, and inspect templates to extract a `TemplateSchema` and validate placeholders before rendering.

### B3. Modern CV / Resume Layout & Styling (`DocxForge.CvStudio`)

Designed specifically for resume/CV templates like the visual styles in your reference image:

* **Layout Archetypes:**
* Single-column clean/executive headers, two-column asymmetric splits (left or right sidebar + main column), top colored/tinted banners with split columns below, and card/grid accent blocks.
* Configurable spacing density (`Compact`, `Standard`, `Spacious`) and optional page-budget guidance to keep CVs crisp and well-balanced.


* **Visual & Structural CV Components:**
* **Header & Profile Blocks:** Name (standard, bold/tracked, or script/display styling), role/headline, elevator pitch/summary, and contact rows (phone, email, city/country, LinkedIn, website/portfolio).
* **Avatar / Portrait Support:** Embed user photos with crop/fit modes (`Cover`, `Contain`, `Fill`), rounded/circular/framed styling where supported, and clean fallback/omission when no photo is provided.
* **Skill & Language Indicators:** Proficiency bars, segmented blocks, dot/circle ratings, level labels, or pill/tag groups built cleanly from OOXML tables, borders, shading, and drawing elements.
* **Experience, Education & Timeline Blocks:** Role/degree titles, organization/institution, location, date ranges (`2022 – Present`), bullet achievements, and optional vertical timeline/marker styling.


* **Theme & Palette Swapping:** Swap color palettes (e.g., navy, charcoal, warm beige/sand, sage/teal, coral/terracotta) and font pairings across a CV template while keeping layout geometry intact.

### B4. Review, Redaction, Security & Conversion

* **Tracked Changes & Comments:** Read, create, accept, or reject revisions (`w:ins`, `w:del`) and manage comments (`comments.xml`).
* **Find, Replace & Scrubbing:** Search/replace across split XML runs (`w:r`), redact sensitive text/fields, and scrub hidden metadata, comments, and tracked changes.
* **Compare `.docx`:** Diff two `.docx` files and output a change report or a redlined `.docx` with native revisions.
* **Protection & Signing:** Apply editing restrictions/protection and OOXML digital signatures.
* **Conversions & Previews (`DocForge.Bridge`):**
* **`DOCX → PDF`:** Render sections, sidebars, tables, typography, and images into PDF pages (with font mapping/substitution for cross-platform containers and an `IExternalDocxConverter` fallback hook for complex/edge-case Word files).
* **`PDF → DOCX`:** Reconstruct editable `.docx` paragraphs, headings, tables, and images from PDFs.
* **Images / Markdown / HTML:** Render `.docx` and `.pdf` pages to PNG/JPG (for template galleries and live CV previews) and export to Markdown or HTML.



---

## 6. Phased Implementation Roadmap

1. **Phase 1 — Foundations:** `PdfForge.Core` (COS parser, `xref`/object streams, filters, incremental writer, repairer) + `DocxForge.Core` (OOXML ZIP/XML package, styles/themes, sections, paragraphs, runs, tables, lists, headers/footers).
2. **Phase 2 — Manipulation & Templating:** `PdfForge.Pages` (merge, split, rotate, crop, compress, watermarks, page numbers) + `DocxForge.Templates` (placeholders, loops, conditionals, content controls, schema validation) + `.docx` merge/split.
3. **Phase 3 — CV Studio, Layout & `DOCX → PDF`:** `DocxForge.CvStudio` (CV layouts, avatars, skill/language widgets, timelines, color/font themes) + `PdfForge.Layout` + `DocxToPdfRenderer` + PNG/JPG preview rendering.
4. **Phase 4 — Extraction, Reconstruction & Diff:** `PdfForge.TextAndDiff` (coordinate text/image extraction, PDF → Markdown, PDF diff) + `PdfToDocxConverter` + `DocxForge.ReviewAndSecurity` (revisions, comments, find/replace/redact, `.docx` diff).
5. **Phase 5 — Forms, Security, Archival & Pluggable Engines:** `PdfForge.FormsAndRedaction` (AcroForms, true PDF redaction) + `PdfForge.Security` (AES encryption/unlock, CMS signing) + `PDF/A` helpers + OCR/Office/HTML/AI extension interfaces.