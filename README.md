# FluentDocx

A modern, fluent .NET library to **create Word `.docx` files and export `.pdf`** — with
**no Microsoft Office dependency**, **no paid NuGet package**, and **no system binary** to
install. Cross-platform (Windows / macOS / Linux). Targets .NET 10 (amended 2026-12-08: was
.NET 8/9/10 — net8/9 only produced Pkcs TFM warnings and nothing tested them).

FluentDocx builds a document through a readable, chainable API on top of an in-memory model.
That model is the single source of truth consumed by two serializers:

| Serializer | Backend | Output |
| --- | --- | --- |
| `IDocxSerializer` | `DocumentFormat.OpenXml` | `.docx` |
| `IPdfExporter` | `SkiaSharp` (the Skia layout engine) | `.pdf` |

The public API never leaks Open XML SDK, PdfPig or SkiaSharp types.

## Install

```bash
dotnet add package FluentDocx
```

## Quick Start

```csharp
using FluentDocx.Model;

using var document = WordDocument.Create("rapport.docx");

document
    .AddHeading("Rapport annuel", 1)
    .AddParagraph("Voici le rapport de l'année 2026.")
    .Header(h => h.AlignCenter().Text("Confidentiel"))
    .Footer(f => f.AlignRight().Text("Page ").PageNumber().Text(" / ").TotalPages())
    .Save();
```

## API Reference

### Document Creation

```csharp
// Create with no stored path (must call SaveAs(path) explicitly)
var document = WordDocument.Create();

// Create and store the output path for later Save()
var document = WordDocument.Create("output.docx");
```

### Load Documents

```csharp
// Synchronous load
var document = WordDocument.Load("template.docx");

// Asynchronous load
var document = await WordDocument.LoadAsync("template.docx");
```

Load reads an existing `.docx` file into the in-memory model, enabling template fill, merge, and redact workflows.

### Load a PDF (v7 §G.1)

```csharp
var document = WordDocument.LoadPdf("scan.pdf");
var document = WordDocument.LoadPdf(pdfStream);
var document = await WordDocument.LoadPdfAsync("scan.pdf");
```

PDF → DOCX is a **reconstruction**, not a round-trip: the `IPdfImporter` seam reads per-glyph geometry with `PdfPig` behind an internal
implementation (no `PdfPig` type appears in a public signature) and rebuilds the model from
lines grouped by baseline, paragraphs split at font-size changes, and images placed at their
bounding box. The engine is substitutable — assign `EngineOptions.PdfImporter` to swap it for
another library or one this project ships later, without the call site changing. Stated limits: paragraphs of the same size merge (a PDF has no
paragraph marks), ruled tables recover through rule detection (a borderless table carries no
evidence and stays plain text), bold and
italic are read from the font details (underline is not — a PDF draws it as a path, not a flag),
margins default, and page size and orientation carry per page — a size change ends the
section before it with a break. What survives is the
text, the sizes, the fonts, the bold/italic flags, the hyperlinks (link annotations recover onto
their runs), the lists (bullet and numbered markers are detected, and a bullet's indent recovers
the level it sits at), the headings (sizes above the
body promote by a size heuristic), the ruled tables (drawn rules recover the grid; cells keep
their run formatting) and the image placement.

### Headings & Paragraphs

```csharp
document.AddHeading("Main Title", 1);   // Level 1–9, default 1
document.AddHeading("Subtitle", 2);
document.AddParagraph("Body text goes here.");

// Per-paragraph formatting
document.AddParagraph(p =>
{
    p.Text = "Styled paragraph";
    p.Bold = true;
    p.Italic = true;
    p.FontSize = 14;
    p.FontName = "Georgia";
    p.Alignment = WordAlignment.Center;
    p.SpacingBefore = 6;
    p.SpacingAfter = 6;
});

// Multi-run paragraph (per-span formatting)
document.AddParagraph(r =>
{
    r.Bold().Text("Bold text");
    r.Italic().FontSize(12).Text(" Italic, smaller");
    r.Color(WordColor.Red).Text(" and red");

    // Decorations and tracking (v7 §D3/§D4 — emitted in .docx)
    r.Underline().Text(" underlined");
    r.UnderlineStyle(WordUnderline.Wave).Text(" wavy");
    r.Strike().Text(" struck");
    r.Superscript().Text("2");
    r.Highlight(WordHighlight.Yellow).Text(" noted");
    r.CharacterSpacing(1.5).Text(" tracked");
});
```

Run-level formatting also covers `AllCaps`, `SmallCaps`, `DoubleStrike`, `Emboss`,
`Imprint`, `Hidden`, `WebHidden`, `NoProof`, `Outline`, `Shadow`, `RightToLeft`,
`ComplexScript`, `SpecVanish` and `SnapToGrid` — the decoration set python-docx
carries (v7 §D4.1). Body-level links use `AddHyperlink` below; a run that states a URL
(`r.Hyperlink(url)`) serializes as a `w:hyperlink` around the run, with the OPC hyperlink
relationship type and a deterministic id (v7 §D4.5).

Paragraph layout is stated on the paragraph: tab stops, the line-spacing rule and where
the text sits relative to the line.

```csharp
// A tab stop is a position in points and how text aligns against it. A literal
// '\t' in run text advances to the next one; the leader fills the gap.
document.AddParagraph(p =>
{
    p.TabStops.Add(new WordTabStop(288, WordTabAlignment.Right, WordTabLeader.Dot));
    p.Text = "Chapter one\t288";
});

// The rule changes the unit of LineSpacing: a multiple of single spacing under
// Multiple, a height in points under Exactly and AtLeast.
document.AddParagraph(p =>
{
    p.LineSpacing = 1.5;
    p.LineSpacingRule = WordLineSpacingRule.Multiple;
    p.Text = "One and a half spaced.";
});
document.AddParagraph(p =>
{
    p.LineSpacing = 14;
    p.LineSpacingRule = WordLineSpacingRule.Exactly;
    p.Text = "Exactly fourteen points tall.";
});

// Where the text sits relative to the line. The run builder's Superscript() and
// Subscript() say the same thing per run; this says it for the paragraph.
document.AddParagraph(p =>
{
    p.Text = "A superscript paragraph.";
    p.VerticalText = WordVerticalTextAlignment.Superscript;
});
```

### Tables

```csharp
document.AddTable(table =>
{
    // Simple rows (cell count normalized to widest row)
    table.AddRow("Column A", "Column B");
    table.AddRow("Row 1", "Value 1");
    table.AddRow("Row 2", "Value 2");

    // Configured rows & cells
    table.AddRow(row =>
    {
        row.AddCell("Bold cell").Bold = true;
        row.AddCell("Shaded").ShadeColor = WordColor.GrayLight;
    });

    // Table-level options
    table.ColumnWidths(150, 200);           // column widths in points
    table.Borders(WordBorder.Single);       // all four sides + inside lines
    table.Borders(WordBorderSide.Bottom, WordBorder.Single);  // one side only (v7 §D2.1)
    table.RepeatHeader();                   // repeat first row on each page
    table.StyleName = "Boxed";              // a named table style (v7 §D3.3)
    table.Alignment = WordTableAlignment.Center;              // v7 §D4.3
    table.Autofit = false;                  // fixed layout (v7 §D4.3)
    table.CellMargins = new WordCellMargins { Top = 6, Bottom = 6, Left = 10.8, Right = 10.8 };

    // Row & cell geometry (v7 §D3.3 / §D4.3)
    table.AddRow(row => { row.RowHeight = 20; row.AddCell("tall"); });
    table.AddRow(row => row
        .AddCell(c => { c.Text = "spans down"; c.RowSpan = 2; })
        .AddCell(c => { c.Text = "wide"; c.ColSpan = 2; c.Width = 72; }));
});
```

### Header & Footer

```csharp
document.Header(h => h.AlignLeft().Text("My Report"));
document.Footer(f => f.AlignCenter()
    .Text("Page ").PageNumber().Text(" of ").TotalPages());
```

Alignment options: `AlignLeft()`, `AlignCenter()`, `AlignRight()`.
Content: literal `Text()` spans and page fields `PageNumber()`, `TotalPages()`.

### Section Breaks

```csharp
document.AddSection();   // starts new section on a fresh page

// State the setup of the section the break ends; the pages around it keep theirs
document.AddSection(s => s.Landscape().Margins(72, 72, 72, 72));

// The document-global setup — the last section's, and the fallback the others answer to
document.PageSetup(p => p.Portrait().HeaderDistance(36));

// One section of a document that already exists — a loaded one included
document.PageSetup(1, s => s.Landscape());
```

`PageSetup` states the orientation (`Landscape()` / `Portrait()`), the page size
(`PageSize(widthPt, heightPt)`), the four margins (`Margins(top, bottom, left, right)`) and
the two chrome distances (`HeaderDistance(pt)` / `FooterDistance(pt)`), all in points. A side
it does not state is not written, so one section can differ without the rest moving; an
orientation stated turns a page size that contradicts it.

The indexed overload numbers sections in document order from zero: a document with `n` breaks
has `n + 1` sections, and the last index — `n` — is the document-global statement, so
`PageSetup(n, …)` and `PageSetup(…)` say the same thing.

### Images

```csharp
// From file path
document.AddImage("logo.png", widthPt: 200);

// From raw bytes
byte[] imageBytes = File.ReadAllBytes("photo.jpg");
document.AddImage(imageBytes, format: "jpeg");
```

Supported formats: PNG, JPEG, GIF, BMP, WebP.

### Hyperlinks

```csharp
document.AddHyperlink("Visit our website", "https://example.com");
```

Body-level hyperlinks round-trip through `Load` — the link and its text survive a
save → load → save (v7 §D4.5).

### Lists

```csharp
document.AddBullet("First bullet point");
document.AddBullet("Second bullet point");
document.AddNumber("First numbered item");
document.AddNumber("Second numbered item");
```

### Rules & Watermarks

```csharp
document.AddRule();                                        // hairline divider, black
document.AddRule(weight: 2.5, color: WordColor.Blue);      // a weighted, coloured rule
document.AddRule(r => { r.Weight = 1.5; r.Color = WordColor.Gray; });

document.SetWatermark("DRAFT", WordColor.Gray, fontSize: 60);
document.ClearWatermark();
```

A rule is a first-class element — a line, not a bordered table — so it is the same
thing in `.docx` (`w:pBdr`) and `.pdf` (v7 §D2.1).

### Notes, Comments & Extended Elements

```csharp
document.AddFootnote("Some explanatory text");
document.AddEndnote("Some end-of-document text");
document.AddComment("Looks good to me");
document.AddComment(c => { c.Text = "Please review"; c.Author = "Jane"; c.Initials = "J"; });

// Fields, bookmarks, content controls, TOC and tracked changes are elements —
// they join the document through AddElements([...]).
document.AddElements([
    new WordField(WordFieldKind.Page),
    new WordBookmark("anchor", "anchored text"),
    new WordContentControl("field-tag") { Text = "fillable" },
    new WordTableOfContents { MaxLevel = 3 },
    new WordRevision(WordRevisionKind.Insertion, "inserted text"),
]);
```

Each carries its own OOXML part or run sequence; see `docs/features.md` §3.1 for
the full element list.

### Styles

```csharp
document.Style("Highlight", s =>
{
    s.Bold = true;
    s.Italic = false;
    s.FontSize = 14;
    s.FontName = "Georgia";
    s.Color = WordColor.Blue;
    s.Alignment = WordAlignment.Center;
});

// Apply a named style to a paragraph
document.AddParagraph(p =>
{
    p.Text = "Styled with named style";
    p.StyleName = "Highlight";
});
```

### Document Properties

```csharp
document.Properties(p =>
{
    p.Author = "Jane Doe";
    p.Title = "Annual Report 2026";
    p.Subject = "Financial Summary";
    p.Keywords = "finance, annual, report";
    p.Created = new DateTime(2026, 1, 1);
    p.Modified = DateTime.Now;

    // v7 §D4.4 — the rest of the OPC core-properties object
    p.Category = "Reports";
    p.Comments = "An abstract of the document";   // the OPC description
    p.LastModifiedBy = "Editor";
    p.Revision = "7";
    p.Version = "1.2";
});
```

Every field round-trips through `Load` → `Save` → `Load`.

### Template Engine (Replace Tokens)

```csharp
using var document = WordDocument.Create("template.docx");
document.AddParagraph("Report for {{Name}} — Year: {{Year}}");
document.Replace("Name", "Jane Doe");
document.Replace("Year", "2026");
document.Save();
```

### Template Blocks & Schema

`ApplyTemplate` fills `{{Token}}`, `{{#each}}` and `{{#if}}` from a data object;
`InspectTemplate` reports what a template contains before you render it (v7 §D.2/§D.4).

```csharp
var data = new
{
    Name = "Jane Doe",
    Rows = new[] { new { Item = "first" }, new { Item = "second" } },
};

// "Report for {{Name}}" with a "{{#each Rows}}" block over the data
document.AddParagraph("Report for {{Name}}");
document.AddParagraph("{{#each Rows}}Item: {{Item}}{{/each}}");
document.ApplyTemplate(data);

var schema = document.InspectTemplate();
// schema.Tokens, schema.Loops, schema.Conditionals — validate your data first
```

An unbound token stays visible rather than vanishing, and a block whose opener and
closer share one paragraph is left as written rather than half-expanded.

### Merge Documents from Data

```csharp
var records = new { Name = "Alice", Department = "Engineering" }[]
{
    new { Name = "Alice", Department = "Engineering" },
    new { Name = "Bob",   Department = "Marketing" },
};

using var template = WordDocument.Create();
template.AddParagraph("Name: {{Name}}");
template.AddParagraph("Dept:  {{Department}}");

template.Merge(records, (rec, doc) =>
{
    doc.Replace("Name", rec.Name);
    doc.Replace("Department", rec.Department);
}, "output/docs/", "docx");
// Produces: output/docs/0.docx, output/docs/1.docx, …

// Asynchronous batch generation
await template.MergeAsync(records, (rec, doc) =>
{
    doc.Replace("Name", rec.Name);
    doc.Replace("Department", rec.Department);
}, "output/docs/", "docx");
// Produces: output/docs/0.docx, output/docs/1.docx, …
```

### Document Operations

```csharp
// Merge several .docx files into one (loads each, appends in order)
var merged = WordDocument.Merge("part1.docx", "part2.docx");
await WordDocument.MergeAsync("part1.docx", "part2.docx");

// One document per section break — content only, no styles or page content
IReadOnlyList<WordDocument> parts = document.SplitBySection();

// A positional report of what differs between two documents
DocumentComparison diff = document.CompareWith(other);
// diff.IsIdentical, diff.Added, diff.Removed, diff.Changed

// Resolve every tracked change
document.AcceptTrackedChanges();    // insertions become content, deletions vanish
document.RejectTrackedChanges();    // insertions vanish, deletions become content

// Remove text matching a predicate
document.Redact(text => text.Contains("confidential"));
```

### Saving

#### Synchronous

```csharp
document.Save();              // reuses path from Create(path), throws if none
document.SaveAs("report.pdf"); // routes by extension (.docx or .pdf)
document.SavePdf("output.pdf"); // forces PDF export regardless of extension
```

`Save()` with no stored path, or an unrecognized extension, throws — there is no silent fallback.

#### Asynchronous

```csharp
await document.SaveAsync();             // same as Save(), but async
await document.SaveAsAsync("report.pdf"); // routes by extension, async
await document.SavePdfAsync("output.pdf"); // forces PDF export, async
```

Async save methods return `Task` so they can be awaited in async contexts (ASP.NET pipelines, file operations, etc.). They use a MemoryStream internally to ensure the serializer gets a seekable stream, then write the buffer to disk asynchronously.

### Deterministic Output

Saving the same document twice produces **byte-identical files** — relationship ids,
zip entry order, timestamps and the core-properties part are all canonical, so two
saves of one document are equal by SHA-256, in one process or across two (v7 §E.0).

```csharp
// The same logical document, saved twice — identical bytes, not just identical content
document.SaveAs("first.docx");
document.SaveAs("second.docx");   // SHA-256(first.docx) == SHA-256(second.docx)
```

This is the prerequisite for digital signatures: a signature is only comparable if
the signed bytes are reproducible — and with deterministic output, it is.

### Digital Signatures

A detached CMS/PKCS#7 signature (SHA-256) over the package bytes, via
`System.Security.Cryptography.Pkcs` (v7 §E). The signature covers the document as
saved, so it lives beside the `.docx`, not inside it; an embedded signature would
have to cover the package that contains it, which only partial (XAdES-style)
signatures solve — out of scope by decision.

```csharp
using System.Security.Cryptography.X509Certificates;
using FluentDocx.Operations;

using var cert = X509Certificate2Loader.Load("signer.pfx", "password");

document.SaveAs("contract.docx");

var signature = DocumentSignature.SignFile("contract.docx", cert);
File.WriteAllBytes("contract.docx.cms", signature);

DocumentSignature.VerifyFile("contract.docx", "contract.docx.cms");   // true
```

Verification checks that the content and the signature agree; whether the signer's
certificate is *trusted* is the caller's decision. Because saving is deterministic,
a signature made over one save verifies against any other save of the same logical
document — in this process or another.

### Conversion — HTML and Markdown

Any document converts to text formats with no new dependency (v7 §F): `ToHtml()`
returns a standalone HTML5 document, `ToMarkdown()` returns Markdown. Both walk the
in-memory model, so they work on a built document and on one loaded from disk alike.

```csharp
document.AddHeading("Report", 1);
document.AddParagraph(r => { r.Bold().Text("bold"); r.Text(" and plain"); });
document.AddTable(t => t.AddRow("a", "b"));

doc.ToHtml();       // <!DOCTYPE html> … <h1>Report</h1> <strong>bold</strong> …
doc.ToMarkdown();   // # Report\n\n**bold** and plain\n\n| a | b | …
```

The mapping is semantic where the target format allows it — headings, emphasis,
pipe tables, lists, links, images as data URIs — and the elements with no equivalent
in the target format render as inline markers, the same way the PDF path renders
them. What each format cannot state (alignment, colour, page breaks in Markdown;
the watermark in HTML) is dropped by statement, documented on `ToHtml`/`ToMarkdown`.

### Import — HTML and Markdown into a document

The same two formats read back in (FR-25). Six methods, each taking a file, a stream
or markup in hand:

```csharp
var doc  = WordDocument.LoadHtml("report.html");   // or LoadHtml(stream)
var doc2 = WordDocument.FromHtml(html);            // markup in hand
var md   = WordDocument.LoadMarkdown("notes.md");  // or LoadMarkdown(stream)
var md2  = WordDocument.FromMarkdown(markdown);
```

`Load(path)` and `LoadAsync(path)` route by extension — `.docx` loads as it always
did, `.html`/`.htm` and `.md`/`.markdown` import. `Load(stream)` has no extension to
route on and stays `.docx`. The two names cannot be merged: a path and a markup string
are both a `string`, and sniffing content to tell them apart would be a silent
fallback. There are no async variants — parsing is CPU work, and `LoadAsync(path)`
routes.

The mapping covers what the model can state: headings, paragraphs, flow containers,
rules, bulleted and numbered lists with nesting, monospace code, tables with
`colspan`/`rowspan` and a repeat header, hyperlinks, images, document properties from
`title`/`meta`, and six inline CSS properties in HTML. Malformed markup imports
best-effort rather than throwing. What the markup could not carry is recorded once per
kind in `LoadIssues` rather than dropped silently:

```csharp
foreach (var issue in doc.LoadIssues)
    Console.WriteLine(issue);   // "html/img: the src names a URL or an absolute path, …"
```

**Images are the trust boundary.** An image comes from a `data:` URI or from a
scheme-less relative path resolved against **the input file's folder**. Absolute
paths, `file:` URLs, a path normalising outside that folder, and every network scheme
are refused and recorded: an import performs no fetch and reads nothing outside the
input's folder. A stream or text input states no folder, so a relative `src` is
recorded rather than resolved against the working directory. `javascript:`,
`vbscript:` and `data:` link hrefs become their text with no anchor.

`ToHtml()` → `FromHtml` → `ToHtml()` is byte-identical, so our own output comes back
as our own output.

### Conversion — DOCX to image

`ToImages()` draws the document as PNGs, one per page (v7 §G.2). These are the PDF
engine's own pages rasterised — the same layout composes them and the same renderer
draws them — so a page and its PDF cannot disagree about where the text goes. A
document that mixes orientations gets images of the different sizes, and the
watermark, headers, footers and page numbering are drawn as they are on the page.

```csharp
var pages = document.ToImages();
for (int i = 0; i < pages.Count; i++)
    File.WriteAllBytes($"page-{i + 1}.png", pages[i]);
```

One pixel per point: a page is drawn at the size the model states in points, so an
A4 page becomes a 595×842 PNG. That is a preview, not a print raster — a caller that
wants more resolution scales the PNG, or renders a document whose points are larger.
No format or resolution parameter is offered until a caller asks for one.

### Fonts (v7 §G.4)

The package ships **Inter** — Regular, Bold, Italic and BoldItalic — so a document that
names it renders the same on a machine that has the family and one that has never heard
of it. Inter is SIL Open Font License 1.1, which permits redistribution; its license and
copyright notice ship beside the fonts. Microsoft's own faces are not redistributable and
are never bundled.

A family the package does not ship is still substituted, exactly as before — and the
substitution is now something you can ask about:

```csharp
var pdf = new SkiaPdfExporter();
var options = EngineOptions.Default with { Pdf = () => pdf };

using var doc = WordDocument.Create(options);
doc.AddParagraph(r => r.FontName("Inter").Text("A family the package ships."));
doc.SavePdf("out.pdf");

pdf.Substitutions;   // empty — Inter was there
```

Reading it means owning the exporter: `EngineOptions.Pdf` is a factory, so an instance
let go has nothing to ask. `Substitutions` is per instance and per export — a second
export replaces what the first recorded.

## Engine configuration

The strategies — the `.docx` serializer, the `.pdf` exporter, the loader and the redactor — are
configured **per document**, not process-globally. Two documents in the same process can use
different strategies without interfering with each other.

```csharp
using FluentDocx.Serialization;

var options = EngineOptions.Default with
{
    Docx     = () => new MyDocxSerializer(),      // Func<IDocxSerializer>
    Redactor = () => new RegexRedactor(@"\d+"),   // Func<IDocxRedactor>
};

var doc = WordDocument.Create(options);
doc.SaveAs("report.docx");

var loaded = WordDocument.Load("input.docx", options);
```

`EngineOptions.Default` uses Open XML for `.docx`, the Skia layout engine for `.pdf`,
`OpenXmlDocxLoader` for loading and `ExactMatchRedactor` for redaction. Every property is
`init`-only, so a document's strategies are fixed when it is constructed and cannot change
underneath it.

## Export to PDF

PDF export runs on the Skia layout engine (v7 Phase G): the same pagination engine that
composes pages draws them as real vector PDF, so the `.pdf` looks like what Word shows for
the same `.docx` — same page geometry, same line breaks, same table geometry, same fonts.
It supports paragraphs, headings, tables (borders, shading, spans, merges, repeating
headers), images, hyperlinks, lists, headers/footers (with PAGE/NUMPAGES resolved),
watermarks, section breaks and the v7 §D3/§D4 formatting surface (run decorations,
underline styles, line-spacing rules, tab stops, character spacing). Route by file
extension (`SaveAs`) or force PDF (`SavePdf`).

Recorded limits of the Skia path: hyperlinks flatten to styled text (Skia exposes no PDF
annotation API), footnotes render inline, and a font family that is not installed is
substituted — the substitution is recorded, not silent.

```csharp
document.SaveAs("rapport.pdf");   // .pdf -> Skia layout engine
document.SavePdf("output.pdf");    // always PDF, regardless of extension
document.SaveAs("report.docx");    // .docx -> Open XML SDK
```

## Dependencies & Independence

FluentDocx has exactly **five** dependencies, all free under permissive licenses
(the governing table is in `CLAUDE.md`):

- **`DocumentFormat.OpenXml`** 3.5.1 — MIT; `.docx` read/write.
- **`SkiaSharp`** 4.159.0 — MIT; the Skia layout engine that draws the PDF.
- **`SkiaSharp.HarfBuzz`** 4.159.0 — MIT; shaping-aware measurement and draw (kerning and
  ligatures enter the advance), the official SkiaSharp companion.
- **`System.Security.Cryptography.Pkcs`** 11.0.0 — MIT, Microsoft first-party; CMS/PKCS#7
  signatures.
- **`PdfPig`** 0.1.16 — Apache-2.0; PDF → `.docx` reconstruction (`LoadPdf`, v7 §G.1). Stops
  behind the `IPdfImporter` seam (public contract, internal implementation) — no `PdfPig` type
  crosses the public boundary. Pinned: pre-1.0.
- **`AngleSharp`** 1.11.1 — MIT; HTML → `.docx` import (FR-25). A spec-compliant HTML5 parser that
  throws nothing on malformed input. No `AngleSharp` type crosses the public boundary.
- **`Markdig`** 1.6.0 — MIT; Markdown → `.docx` import (FR-25). One `UseAdvancedExtensions`
  pipeline. No `Markdig` type crosses the public boundary.

`Bogus` is test-only (never referenced by a shipped assembly);
`BenchmarkDotNet` is permitted but not yet added.

There is **no** LibreOffice/`soffice`, **no** Word/COM, **no** paid package. "Zero binary"
means no *install-time* system binary; Skia ships its platform-native assets inside NuGet
packages, and fonts resolve from the system through Skia's font manager — a family that is
not installed is substituted and the substitution recorded, not silent.

## Status

The engine covers document creation, manipulation and export across `.docx` and
`.pdf`: paragraphs, headings (1–9), tables (per-side borders, shading, col-span,
vertical merge, row height, cell margins, table style, alignment, autofit, per-cell
width), rules, watermarks, fields, bookmarks, footnotes/endnotes, comments, content
controls, table of contents, section breaks, images, hyperlinks, lists, named
styles, document properties, a template engine (token replace, `{{#each}}`/`{{#if}}`
blocks, schema inspection, batch merge), document operations (merge, split, compare,
tracked changes, redaction), **deterministic output**, **HTML/Markdown conversion**
(v7 §F), **HTML/Markdown import** (`LoadHtml`/`FromHtml`/`LoadMarkdown`/`FromMarkdown`, FR-25),
and **PDF → DOCX reconstruction** (`LoadPdf`, v7 §G.1 — slice 1 on
`feature/g1-pdf-to-docx`). The python-docx formatting-property gaps are closed (v7 §D3/§D4) — the measured comparison, and the
architectural tail it deliberately deferred, are in `docs/features-gap-python-docx.md`
— and saves are byte-reproducible (v7 §E.0).

`docs/features.md` is the verified feature specification; `docs/superpowers/plans/`
holds the governing design document; `docs/features-gap-python-docx.md` and
`docs/features-gap.md` are the measured comparisons against python-docx and
Aspose.Words.

### Roadmap

- **v1**: Build-from-zero .docx + PDF export (complete).
- **v2.1**: Section breaks, document-global header/footer, PAGE/NUMPAGES fields (complete).
- **v3.1**: Rich multi-run text (`WordRunBuilder`), named styles, metadata properties, per-element alignment/spacing (complete).
- **v3.2**: Tables v2 — borders, shading, column widths, repeat header, cell col-span (complete).
- **v7 A–C**: Solution collapse, engine hardening, DOM completion, document operations (complete).
- **v7 D–D2**: Template engine (loops, conditionals, schema), CV template fidelity (complete).
- **v7 D3–D4**: python-docx formatting parity — run decorations, underline styles, paragraph formatting, table geometry, core properties (complete).
- **v7 E.0**: Deterministic serialisation — the prerequisite for signatures (complete).
- **v7 E**: CMS/PKCS#7 signatures via `System.Security.Cryptography.Pkcs` (complete).
- **v7 F**: Conversion — DOCX → HTML and DOCX → Markdown, no new dependency (complete).
- **v7 G**: Skia PDF layout engine + Word-fidelity fixes (complete in bounded scope, 2026-12-12;
  the font-metrics residue against Word is open by decision — a per-face line-metrics table
  effort that needs a plan of its own).
- **v7 G.1**: PDF → DOCX — `LoadPdf` on `feature/g1-pdf-to-docx`: text, sizes, fonts, images,
  bold/italic (slice 1), then hyperlinks, lists, headings and async `LoadPdfAsync` (2026-12-13),
  tables through rule detection (2026-12-13), the layout and fidelity slices and bullet levels
  from their indent (2026-12-14). Every slice has landed.
- **v7 G.2**: DOCX → image — `ToImages()`, the PDF engine's pages rasterised (complete, 2026-12-13).
- **v7 G.4**: Bundling a font — the package ships Inter, and `SkiaPdfExporter.Substitutions`
  reports what a render had to swap (complete, 2026-12-13).
- **Quality**: benchmarks, integration hardening (pending).

### Known limitations

- Header/footer is document-global, and **per-section chrome round-trips through `Load`** — a loaded `WordSection` carries its own geometry, chrome distances and header/footer content, and the serializer and PDF renderer honour them (v7 Phase G task 11). Per-section and document-global geometry are **authorable** through `PageSetup` (fidelity Phase 3, 2026-12-13) — including a section a document was *loaded* with, by index: `PageSetup(1, s => s.Landscape())`. The sections themselves are still not exposed as objects (`WordSection` is internal, and its chrome sides are internal too), so a section is addressed by index, never held. `Landscape()` / `Portrait()` turn a size a document already states, and the loader reads `w:pgSz/@w:orient` back — an orientation survives a round trip as a statement, not only as a size. First-page/even-page variants are absent.
- **One alignment** per header/footer block (no mixed left/right on the same line); a header's paragraphs flatten into that single alignment.
- Header/footer content supports only plain text + PAGE/NUMPAGES fields (no bold / italic / font size inside them).
- Lists carry per-level indents and bullet glyphs in `.docx` (`WordListItem.IndentLevel` drives `w:ilvl` and the numbering part's per-level geometry); the Skia `.pdf` path renders every level at one indent.
- Tables: ragged rows are normalized to the widest row.
- The v7 §D3/§D4 formatting (run decorations, underline styles, line-spacing rules, tab stops, character spacing) is rendered by the Skia `.pdf` path as well as `.docx`; hyperlinks flatten to styled text and footnotes render inline in the PDF (recorded limits of the Skia path).
- Run-level `WordRunBuilder.Hyperlink(...)` serializes (a `w:hyperlink` around the run, OPC hyperlink relationship, deterministic id) and body-level `AddHyperlink` round-trips (v7 §D4.5).
- The body-level `AddHyperlink` relationship type is `http://www.w3.org/1999/xlink`, not the OPC hyperlink type; the round-trip is unaffected, but whether Word renders the link as clickable is a fidelity question still open (v7 §D4.5). The run-level path uses the OPC type.
- Signatures are **detached** CMS/PKCS#7 messages over the package bytes (§E); OOXML-embedded (XAdES-style) signatures are out of scope.
- **One family is bundled** — Inter, in four static weights (v7 §G.4). A document naming any other family renders it only where the machine has it, and the substitution is reported by `SkiaPdfExporter.Substitutions` rather than raised. The built-in CvStudio themes still name Garamond, Merriweather and Lato; re-pointing them at the shipped family is a visual decision, not a consequence of bundling.

## Develop

```bash
dotnet build     # net10.0
dotnet test      # xUnit
```

Run the sample project:

```bash
dotnet run --project FluentDocx.Samples
```

Guard the dependency rule (only the packages in CLAUDE.md's allowed-deps table):

```bash
dotnet list package --project FluentDocx/FluentDocx.csproj
```
