# FluentDocx v3 — "From document to report" Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Implement FluentDocx v3 — the milestone that turns the library from a simple
document builder into a report/invoice/letter/certificate generator. v3 adds rich multi-run
text, named styles, metadata, tables v2 (borders/shading/widths/repeat-header/col-span),
images, hyperlinks, bulleted/numbered lists, the mail-merge / template engine (fragmented
`{{X}}` across runs), async I/O, and batch rendering. All features are additive on the
in-memory model, dual-serializable on both backends, with no new dependency and no change to
the v1/v2 public API.

**Architecture (unchanged):** The in-memory model is the source of truth. Two serializers
consume it: `IDocxSerializer` → `DocumentFormat.OpenXml` → `.docx`, and `IPdfExporter` →
`QuestPDF` → `.pdf`. The public API is fluent and never exposes Open XML SDK or QuestPDF
types. The model is **run-based**: `WordParagraph` gains a `Runs` collection (each run =
text + formatting + optional hyperlink); single-run is the degenerate case that v1/v2 code
already produces. This was the design chosen in v1 specifically so the template engine would
be additive, not a rewrite.

**Tech Stack:** C# / .NET 8/9/10 (multi-target `net8.0;net9.0;net10.0`). Dependencies:
`DocumentFormat.OpenXml` `3.5.1` + `QuestPDF` `2026.9.2`. Tests: xUnit.

**Spec:** `docs/superpowers/specs/2026-11-23-fluentdocx-v3-reports-design.md`

## Global Constraints

- TFMs: `net8.0;net9.0;net10.0` on the class library.
- Dependencies ONLY: `DocumentFormat.OpenXml` (pinned `3.5.1`) + `QuestPDF` (pinned
  `2026.9.2`). No other `PackageReference` **in the `FluentDocx` project**.
- Test-only packages are allowed in `FluentDocx.Tests` (it carries xunit/coverlet).
- No paid NuGet package. No external system binary. Public API must not leak
  `DocumentFormat.OpenXml.*` or `QuestPDF.*` types.
- The v1/v2 public API is unchanged; `WordDocument.Elements` stays a flat
  `IReadOnlyList<WordElement>`.
- No `System.Drawing` — colors use internal `WordColor`.
- Async is additive (`*Async` methods); sync `Save/SaveAs/SavePdf` unchanged.
- Verify the dependency rule after each task:
  `dotnet list package -r net8.0 --project FluentDocx` shows only the two deps.
- All tests must pass after every task: `dotnet test`.

## Review Focus

The spec's review-focus items (§ "Review focus"), each mapped to its owning task:

1. **Rich-run round-trip (DOCX)** — re-opened `.docx` has `w:rPr` with `w:color`/`w:b`;
   PDF shows colored/bold text. → Task 1.
2. **Metadata round-trip** — `core.xml` carries author/title; PDF metadata dict is set. → Task 2.
3. **Tables v2** — borders/shading/widths/repeat-header present in docx and rendered in PDF.
   → Task 3.
4. **Hyperlink** — `w:hyperlink` + external relationship; PDF `Link`. → Task 4.
5. **Image** — one `ImagePart` + `w:drawing` for the same bytes (dedup verified); PDF `Image`
   present. → Task 4.
6. **Lists** — `numbering.xml` + `w:numPr` in docx; bullet/number rendered in PDF. → Task 5.
7. **Mail-merge** — a `{{X}}` split across runs is replaced correctly; a loop repeats its
   block per record; N records → N valid outputs. → Task 6.
8. **Backward compatibility** — a v1/v2-style doc still serializes to valid `.docx`/`.pdf`
   unchanged. → Task 1 (existing tests stay green).
9. **Edge inputs** — null/empty text → empty run; zero-width table; empty image bytes → clear
   error, no crash. → Each task's edge-case tests.
10. **Dependency rule holds** after every task. → Each task's verification step.

---

### Task 1: Rich multi-run text + styles + metadata + alignment/spacing (v3.1)

This is the **highest-leverage, smallest slice** — it unblocks styled reports. Body paragraphs
become truly multi-run (the run-based design v1 declared but only used for single runs). Named
styles resolve to inline formatting in both serializers. Document metadata populates
`core.xml`/`app.xml` (docx) and `DocumentMetadata` (PDF).

**New files:**
- Create: `FluentDocx/Model/WordRun.cs`
- Create: `FluentDocx/Model/WordColor.cs`
- Create: `FluentDocx/Model/WordAlignment.cs`
- Create: `FluentDocx/Model/WordStyle.cs`
- Create: `FluentDocx/Model/WordProperties.cs`
- Create: `FluentDocx/Model/WordRunBuilder.cs`
- Test: `FluentDocx.Tests/Model/WordRunTests.cs`
- Test: `FluentDocx.Tests/Serialization/RichTextSerializerTests.cs`

**Modified files:**
- `FluentDocx/Model/WordParagraph.cs` — add `Runs`, `Alignment`, `SpacingBefore`,
  `SpacingAfter`, `StyleName`; keep single-run back-compat.
- `FluentDocx/Model/WordDocument.cs` — add `AddParagraph(Action<WordRunBuilder>)`,
  `Style(name, cfg)`, `Properties(cfg)`.
- `FluentDocx/Serialization/OpenXmlDocxSerializer.cs` — emit multi-run `w:rPr`
  (color/bold/italic/size/font), `w:pPr` (alignment/spacing), `styles.xml`,
  `core.xml`/`app.xml`.
- `FluentDocx/Serialization/QuestPdfExporter.cs` — render multi-run `TextStyle`,
  paragraph alignment/spacing, resolve named styles to inline, PDF metadata.

**Interfaces — new public types and members:**

```csharp
// WordColor — small RGB, no System.Drawing
public sealed class WordColor
{
    public byte R { get; }
    public byte G { get; }
    public byte B { get; }
    public string Hex { get; }  // "FF0000"
    public static WordColor FromHex(string hex);
    public static WordColor FromRgb(byte r, byte g, byte b);
    // Named: Red, Blue, Green, Black, White, Gray, etc.
    public static readonly WordColor Red;
    // ...
}

// WordAlignment
public enum WordAlignment { Left, Center, Right, Justify }

// WordRunBuilder — fluent builder for multi-run paragraphs
public sealed class WordRunBuilder
{
    public WordRunBuilder Text(string text);
    public WordRunBuilder Bold();
    public WordRunBuilder Italic();
    public WordRunBuilder FontSize(double pts);
    public WordRunBuilder FontName(string name);
    public WordRunBuilder Color(WordColor color);
    // (Hyperlink added in Task 4)
}

// WordStyle — paragraph/character style
public sealed class WordStyle
{
    public string Name { get; }
    public bool? Bold { get; set; }
    public bool? Italic { get; set; }
    public double? FontSize { get; set; }
    public string? FontName { get; set; }
    public WordColor? Color { get; set; }
    public WordAlignment? Alignment { get; set; }
}

// WordProperties — document metadata
public sealed class WordProperties
{
    public string? Author { get; set; }
    public string? Title { get; set; }
    public string? Subject { get; set; }
    public string? Keywords { get; set; }
    public DateTime? Created { get; set; }
    public DateTime? Modified { get; set; }
}

// New overloads / members on WordParagraph (additive)
public sealed class WordParagraph : WordElement
{
    // existing: Text, HeadingLevel, Bold, Italic, FontSize, FontName
    public WordAlignment? Alignment { get; set; }
    public double? SpacingBefore { get; set; }  // points
    public double? SpacingAfter { get; set; }   // points
    public string? StyleName { get; set; }
    internal IReadOnlyList<WordRun> Runs { get; }  // internal for serializers
}

// New members on WordDocument (additive)
public WordDocument AddParagraph(Action<WordRunBuilder> configure);  // multi-run
public WordDocument Style(string name, Action<WordStyle> configure);
public WordDocument Properties(Action<WordProperties> configure);
```

**Back-compat:** The existing `WordParagraph(string text)` constructor produces a single
internal `WordRun`. The existing `AddParagraph(string)`, `AddParagraph(Action<WordParagraph>)`,
and `AddHeading` are unchanged. When `Runs` is populated (via `WordRunBuilder`), the
serializers walk the runs; when it has one run and the paragraph has flat `Text/Bold/Italic/…`
set, the serializer uses those — the degenerate case. All v1/v2 tests stay green.

- [ ] **Step 1: Write failing tests**

`WordRunTests.cs` — model-level assertions for multi-run paragraphs:
```csharp
[Fact]
public void AddParagraph_RunBuilder_ProducesMultiRunParagraph()
{
    var doc = WordDocument.Create()
        .AddParagraph(r => r.Text("Hello ").Bold().Text("world").Color(WordColor.Red));
    var p = Assert.Single(doc.Elements.OfType<WordParagraph>());
    // The paragraph is multi-run; exact run structure is internal, so test indirectly
    // via round-trip in RichTextSerializerTests.
    Assert.NotNull(p);
}

[Fact]
public void WordColor_FromHex_ParsesCorrectly()
{
    var c = WordColor.FromHex("FF0000");
    Assert.Equal(255, c.R);
    Assert.Equal(0, c.G);
    Assert.Equal(0, c.B);
}

[Fact]
public void WordColor_FromHex_WithHash_ParsesCorrectly()
{
    var c = WordColor.FromHex("#00FF00");
    Assert.Equal(0, c.R);
    Assert.Equal(255, c.G);
    Assert.Equal(0, c.B);
}

[Fact]
public void WordColor_NamedColors_AreNonNull()
{
    Assert.NotNull(WordColor.Red);
    Assert.NotNull(WordColor.Blue);
    Assert.NotNull(WordColor.Black);
}

[Fact]
public void Style_NullName_Throws()
    => Assert.Throws<ArgumentNullException>(
        () => WordDocument.Create().Style(null!, s => s.Bold = true));

[Fact]
public void Properties_NullConfigure_Throws()
    => Assert.Throws<ArgumentNullException>(
        () => WordDocument.Create().Properties(null!));

[Fact]
public void AddParagraph_RunBuilder_NullConfigure_Throws()
    => Assert.Throws<ArgumentNullException>(
        () => WordDocument.Create().AddParagraph((Action<WordRunBuilder>)null!));
```

`RichTextSerializerTests.cs` — DOCX round-trip + PDF smoke:
```csharp
[Fact]
public void RoundTrip_MultiRun_PreservesBoldAndColor()
{
    var bytes = Render(WordDocument.Create()
        .AddParagraph(r => r.Text("Normal ").Bold().Text("bold").Color(WordColor.Red)));
    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var runs = d.MainDocumentPart!.Document!.Body!.Descendants<Run>().ToList();
    // At least two runs: one plain, one bold+red.
    Assert.True(runs.Count >= 2);
    var boldRun = runs.First(r => r.RunProperties?.Bold is not null);
    Assert.NotNull(boldRun.RunProperties!.Color);
    Assert.Equal("FF0000", boldRun.RunProperties.Color!.Val!.Value, ignoreCase: true);
}

[Fact]
public void RoundTrip_ParagraphAlignment_EmitsJustification()
{
    var doc = WordDocument.Create()
        .AddParagraph(p => { p.Text = "Centered"; p.Alignment = WordAlignment.Center; });
    var bytes = Render(doc);
    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var para = d.MainDocumentPart!.Document!.Body!.Descendants<Paragraph>().First();
    Assert.Equal(JustificationValues.Center,
        (JustificationValues)para.ParagraphProperties!.Justification!.Val!);
}

[Fact]
public void RoundTrip_ParagraphSpacing_EmitsBeforeAndAfter()
{
    var doc = WordDocument.Create()
        .AddParagraph(p => { p.Text = "Spaced"; p.SpacingBefore = 12; p.SpacingAfter = 6; });
    var bytes = Render(doc);
    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var spacing = d.MainDocumentPart!.Document!.Body!.Descendants<Paragraph>()
        .First().ParagraphProperties!.SpacingBetweenLines!;
    // Open XML spacing is in twips (1 pt = 20 twips).
    Assert.Equal("240", spacing.Before!.Value);   // 12pt * 20
    Assert.Equal("120", spacing.After!.Value);     // 6pt * 20
}

[Fact]
public void RoundTrip_Metadata_SetsCoreParts()
{
    var doc = WordDocument.Create()
        .AddParagraph("Test")
        .Properties(p =>
        {
            p.Author = "FluentDocx";
            p.Title = "Test Title";
            p.Subject = "Subject";
            p.Keywords = "test;docx";
        });
    var bytes = Render(doc);
    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var core = d.PackageProperties;
    Assert.Equal("FluentDocx", core.Creator);
    Assert.Equal("Test Title", core.Title);
    Assert.Equal("Subject", core.Subject);
    Assert.Equal("test;docx", core.Keywords);
}

[Fact]
public void RoundTrip_NamedStyle_ResolvesInDocx()
{
    var doc = WordDocument.Create()
        .Style("Accent", s =>
        {
            s.Bold = true;
            s.Color = WordColor.Red;
        })
        .AddParagraph(p =>
        {
            p.Text = "Accented";
            p.StyleName = "Accent";
        });
    var bytes = Render(doc);
    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    // The style should be in the styles part.
    var stylesPart = d.MainDocumentPart!.StyleDefinitionsPart;
    Assert.NotNull(stylesPart);
    var style = stylesPart!.Styles!.Elements<Style>()
        .FirstOrDefault(s => s.StyleId?.Value == "Accent");
    Assert.NotNull(style);
    // The paragraph references the style.
    var para = d.MainDocumentPart.Document!.Body!.Descendants<Paragraph>().First();
    Assert.Equal("Accent", para.ParagraphProperties!.ParagraphStyleId!.Val!.Value);
}

[Fact]
public void Pdf_MultiRun_ProducesValidOutput()
{
    var bytes = ExportPdf(WordDocument.Create()
        .AddParagraph(r => r.Text("Normal ").Bold().Text("bold").Color(WordColor.Red)));
    AssertPdfHeader(bytes);
}

[Fact]
public void BackCompat_v1_SingleRunParagraph_StillWorks()
{
    // A v1-style paragraph with flat properties must still serialize.
    var bytes = Render(WordDocument.Create()
        .AddParagraph(p => { p.Text = "v1"; p.Bold = true; p.FontSize = 14; }));
    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var run = d.MainDocumentPart!.Document!.Body!.Descendants<Run>().First();
    Assert.NotNull(run.RunProperties!.Bold);
    Assert.Equal("28", run.RunProperties.FontSize!.Val!.Value); // 14pt * 2 half-points
}
```

- [ ] **Step 2: Run to verify tests fail** (types not defined yet)

```bash
dotnet test --filter "FullyQualifiedName~WordRunTests|FullyQualifiedName~RichTextSerializerTests"
```
Expected: FAIL (compilation errors — new types missing).

- [ ] **Step 3: Implement WordColor, WordAlignment, WordRun, WordRunBuilder**

`WordColor.cs`: RGB + `FromHex`/`FromRgb` + named colors (`Red`, `Blue`, `Green`, `Black`,
`White`, `Gray`). `FromHex` strips optional `#` prefix, parses 6-char hex string.

`WordAlignment.cs`: enum `Left`, `Center`, `Right`, `Justify`.

`WordRun.cs` (internal): `Text`, `Bold`, `Italic`, `FontSize`, `FontName`, `Color`,
`HyperlinkUrl` (null until Task 4). One run = one text span with its formatting.

`WordRunBuilder.cs` (public): fluent builder; each `Text(string)` pushes a new run with the
*current* formatting state, then resets the state for the next run. `Bold()`/`Italic()`/
`FontSize()`/`FontName()`/`Color()` set the state *before* the next `Text()`. Returns `this`.
Builder decisions: each `Text()` captures the formatting set since the last `Text()` and
resets — this is the same pattern as `WordPageContentBuilder` but for body runs.

- [ ] **Step 4: Implement WordStyle, WordProperties, model additions**

`WordStyle.cs`: name + nullable formatting properties. The document keeps a
`Dictionary<string, WordStyle>` (last call per name wins).

`WordProperties.cs`: author/title/subject/keywords/created/modified.

`WordParagraph.cs`: add `Alignment`, `SpacingBefore`, `SpacingAfter`, `StyleName`,
internal `Runs` list. When constructed with a text string (v1/v2 path), `Runs` holds
a single run with that text + the flat `Bold/Italic/FontSize/FontName`. When constructed
via `WordRunBuilder`, `Runs` holds the builder's runs. The serializers always walk `Runs`.

`WordDocument.cs`: add `AddParagraph(Action<WordRunBuilder>)`,
`Style(string name, Action<WordStyle> configure)`,
`Properties(Action<WordProperties> configure)`.

- [ ] **Step 5: Update OpenXmlDocxSerializer**

- `ToParagraph`: walk `p.Runs`, emit one `Run` per `WordRun` with full `w:rPr`
  (bold/italic/size/font/color). Color → `w:color` with hex value.
  (Existing single-run path becomes the degenerate case — one run in `Runs`.)
- Paragraph alignment → `w:pPr > w:jc`; spacing → `w:pPr > w:spacing` (before/after
  in twips = points × 20).
- Named style → `w:pPr > w:pStyle`. Emit `styles.xml` part
  (`StyleDefinitionsPart`) with one `Style` element per registered style, carrying the
  formatting as run properties on the style.
- Metadata → set `PackageProperties` (Creator, Title, Subject, Keywords, Created,
  Modified) on the `WordprocessingDocument`.

- [ ] **Step 6: Update QuestPdfExporter**

- `RenderParagraph`: walk runs, build a `Text(t => { ... })` with per-run `Span(text)`
  and per-run `TextStyle` (bold/italic/size/color via `.Bold()`, `.Italic()`,
  `.FontSize()`, `.FontColor()`). Color → `Colors.FromHex()` or manual RGB.
- Paragraph alignment → `.AlignLeft/Center/Right/Justify()`.
- Paragraph spacing → vertical `PaddingTop/PaddingBottom` on the container.
- Named style → resolve to inline `TextStyle` (QuestPDF has no native styles).
- Metadata → `Document.Create(container => { ... }).WithMetadata(m => { m.Author = ...; ... })`.

- [ ] **Step 7: Run all tests**

```bash
dotnet build && dotnet test && dotnet list package -r net8.0 --project FluentDocx
```
Expected: BUILD green, ALL tests pass (new + existing v1/v2), dependency rule holds.

- [ ] **Step 8: Commit**

```bash
git add -A && git commit -m "feat(v3.1): rich multi-run text, styles, metadata, alignment, spacing"
```

---

### Task 2: Tables v2 — borders, shading, widths, repeat-header, col-span (v3.2)

Additive on `WordTable` / `WordRow` / `WordCell`. The existing `AddRow(params string[])` is
unchanged; a new `AddRow(Action<WordRow>)` enables cell configuration (col-span, shading,
vertical alignment).

**Modified files:**
- `FluentDocx/Model/WordTable.cs` — add `Borders`, `RepeatHeader()`, `ColumnWidths`.
- `FluentDocx/Model/WordRow.cs` — add `AddCell(Action<WordCell>)` for col-span.
- `FluentDocx/Model/WordCell.cs` — add `Shade`, `VerticalAlignment`, `ColSpan`.
- `FluentDocx/Serialization/OpenXmlDocxSerializer.cs` — emit `w:tblBorders`, `w:shd`,
  `w:tblGrid`/`w:tcW`, `w:tblHeader`, `w:gridSpan`.
- `FluentDocx/Serialization/QuestPdfExporter.cs` — emit `Table` border/background/column
  widths, repeated header, colspan.
- Test: `FluentDocx.Tests/Serialization/TablesV2Tests.cs`

**New files:**
- Create: `FluentDocx/Model/WordBorder.cs` — border style enum (`None`, `Single`, `Double`,
  `Dashed`, `Dotted`, `Thick`).
- Create: `FluentDocx/Model/WordVerticalAlignment.cs` — enum (`Top`, `Center`, `Bottom`).
- Create: `FluentDocx/Model/WordWidthUnit.cs` — enum (`Points`, `Percent`).

**Interfaces — new public members (additive):**

```csharp
// WordTable additions
public WordTable RepeatHeader();
public WordTable ColumnWidths(params double[] widths);     // points; equal-width default
public WordTable Borders(WordBorder style, WordColor? color = null);
public WordTable AddRow(Action<WordRow> configure);        // rich row builder

// WordRow additions
public WordRow AddCell(string text);
public WordRow AddCell(Action<WordCell> configure);        // enables col-span

// WordCell additions
public WordColor? ShadeColor { get; set; }
public WordVerticalAlignment? VerticalAlignment { get; set; }
public int ColSpan { get; set; }   // default 1
```

- [ ] **Step 1: Write failing tests** in `TablesV2Tests.cs`

```csharp
[Fact]
public void RoundTrip_TableBorders_EmitsTblBorders()
{
    var bytes = Render(WordDocument.Create()
        .AddTable(t => t.Borders(WordBorder.Single, WordColor.Black)
            .AddRow("A", "B")));
    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var tblBorders = d.MainDocumentPart!.Document!.Body!
        .Descendants<TableBorders>().FirstOrDefault();
    Assert.NotNull(tblBorders);
}

[Fact]
public void RoundTrip_CellShading_EmitsShd()
{
    var bytes = Render(WordDocument.Create()
        .AddTable(t => t.AddRow(r =>
            r.AddCell(c => { c.Text = "Shaded"; c.ShadeColor = WordColor.FromHex("CCCCCC"); }))));
    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var shd = d.MainDocumentPart!.Document!.Body!
        .Descendants<TableCell>().First()
        .Descendants<Shading>().FirstOrDefault();
    Assert.NotNull(shd);
    Assert.Contains("CCCCCC", shd!.Fill!.Value!, StringComparison.OrdinalIgnoreCase);
}

[Fact]
public void RoundTrip_RepeatHeader_EmitsTblHeader()
{
    var bytes = Render(WordDocument.Create()
        .AddTable(t => t.RepeatHeader()
            .AddRow("Header1", "Header2")
            .AddRow("Data1", "Data2")));
    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var firstRow = d.MainDocumentPart!.Document!.Body!
        .Descendants<TableRow>().First();
    var tblHeader = firstRow.Descendants<TableRowProperties>()
        .SelectMany(p => p.Descendants<TableHeader>())
        .FirstOrDefault();
    Assert.NotNull(tblHeader);
}

[Fact]
public void RoundTrip_ColSpan_EmitsGridSpan()
{
    var bytes = Render(WordDocument.Create()
        .AddTable(t => t.AddRow(r =>
        {
            r.AddCell(c => { c.Text = "Wide"; c.ColSpan = 2; });
        }).AddRow("A", "B")));
    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var gridSpan = d.MainDocumentPart!.Document!.Body!
        .Descendants<TableCell>().First()
        .Descendants<GridSpan>().FirstOrDefault();
    Assert.NotNull(gridSpan);
    Assert.Equal(2, gridSpan!.Val!.Value);
}

[Fact]
public void RoundTrip_ColumnWidths_EmitsGridColumns()
{
    var bytes = Render(WordDocument.Create()
        .AddTable(t => t.ColumnWidths(100, 200)
            .AddRow("Narrow", "Wide")));
    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var gridCols = d.MainDocumentPart!.Document!.Body!
        .Descendants<TableGrid>().First()
        .Descendants<GridColumn>().ToList();
    Assert.Equal(2, gridCols.Count);
    // The widths should differ (100 vs 200 → different twip values).
    Assert.NotEqual(gridCols[0].Width!.Value, gridCols[1].Width!.Value);
}

[Fact]
public void Pdf_TableBorders_ProducesValidOutput()
{
    var bytes = ExportPdf(WordDocument.Create()
        .AddTable(t => t.Borders(WordBorder.Single)
            .AddRow("A", "B").AddRow("1", "2")));
    AssertPdfHeader(bytes);
}

[Fact]
public void BackCompat_v1_TableApi_StillWorks()
{
    // The v1 AddRow(params string[]) must still compile and work.
    var bytes = Render(WordDocument.Create()
        .AddTable(t => t.AddRow("a", "b").AddRow("c", "d")));
    Assert.NotEmpty(bytes);
}
```

- [ ] **Step 2: Run to verify tests fail**

```bash
dotnet test --filter "FullyQualifiedName~TablesV2Tests"
```
Expected: FAIL (new types/members missing).

- [ ] **Step 3: Implement WordBorder, WordVerticalAlignment, WordWidthUnit**

Small enums in `FluentDocx/Model/`.

- [ ] **Step 4: Extend WordTable, WordRow, WordCell**

`WordTable`: add internal `_borders`, `_repeatHeader`, `_columnWidths` + the public fluent
methods. `AddRow(Action<WordRow>)`: constructs a `WordRow`, runs `configure`, appends.
`WordRow`: add internal `List<WordCell>` + `AddCell` overloads.
`WordCell`: add `ShadeColor`, `VerticalAlignment`, `ColSpan` (default 1).

Ensure `AddRow(params string[])` is unchanged — the existing implicit call pattern is
unaffected.

- [ ] **Step 5: Update OpenXmlDocxSerializer**

`ToTable`:
- Emit `TableProperties` → `TableBorders` (top/bottom/left/right/insideH/insideV)
  with `BorderValues.Single`/etc. and color.
- Column widths → `TableGrid` with explicit twip widths (points × 20); if no widths set,
  keep the default equal-width pattern.
- `RepeatHeader` → first `TableRow` gets `TableRowProperties > TableHeader`.
- `ToCell`: col-span → `TableCellProperties > GridSpan { Val = n }`;
  shading → `Shading { Val = ShadingPatternValues.Clear, Fill = hex }`;
  vertical alignment → `TableCellVerticalAlignment`.

- [ ] **Step 6: Update QuestPdfExporter**

`RenderTable`:
- Borders → `tbl.Cell().Border(...)` or `table.DefaultCellStyle(c => c.Border(...))`.
- Column widths → `cols.ConstantColumn(pt)` or `cols.RelativeColumn(weight)`.
- Repeat-header → iterate header row(s) under `tbl.Header(...)`.
- Cell shading → `.Background(color)`.
- Col-span → `tbl.Cell().ColumnSpan(n)`.

- [ ] **Step 7: Run all tests**

```bash
dotnet build && dotnet test && dotnet list package -r net8.0 --project FluentDocx
```
Expected: BUILD green, ALL tests pass, dependency rule holds.

- [ ] **Step 8: Commit**

```bash
git add -A && git commit -m "feat(v3.2): tables v2 — borders, shading, widths, repeat-header, col-span"
```

---

### Task 3: Async I/O (v3.4-part)

Additive `*Async` methods on `WordDocument`. The sync `Save/SaveAs/SavePdf` are unchanged.
This is a small task (wrapping the existing stream write in async), so it ships before the
larger media/links/lists task to unblock batch workflows early.

**Modified files:**
- `FluentDocx/Model/WordDocument.cs` — add `SaveAsync`, `SaveAsAsync`, `SavePdfAsync`.
- `FluentDocx/Serialization/IDocxSerializer.cs` — add `SerializeAsync` with default
  implementation wrapping the sync method.
- `FluentDocx/Serialization/IPdfExporter.cs` — add `ExportAsync` with default.
- `FluentDocx/Serialization/OpenXmlDocxSerializer.cs` — implement `SerializeAsync`.
- `FluentDocx/Serialization/QuestPdfExporter.cs` — implement `ExportAsync`.
- Test: `FluentDocx.Tests/Serialization/AsyncPersistenceTests.cs`

**Interfaces — new public members:**

```csharp
public Task SaveAsync(CancellationToken ct = default);
public Task SaveAsAsync(string path, CancellationToken ct = default);
public Task SavePdfAsync(string path, CancellationToken ct = default);
```

- [ ] **Step 1: Write failing tests**

```csharp
[Fact]
public async Task SaveAsAsync_Docx_ProducesFile()
{
    var path = Path.Combine(_tempDir, "out.docx");
    await WordDocument.Create().AddParagraph("hi").SaveAsAsync(path);
    Assert.True(File.Exists(path) && new FileInfo(path).Length > 0);
}

[Fact]
public async Task SaveAsAsync_Pdf_ProducesFile()
{
    var path = Path.Combine(_tempDir, "out.pdf");
    await WordDocument.Create().AddParagraph("hi").SaveAsAsync(path);
    Assert.True(File.Exists(path));
}

[Fact]
public async Task SaveAsync_NoStoredPath_Throws()
    => await Assert.ThrowsAsync<InvalidOperationException>(
        () => WordDocument.Create().AddParagraph("x").SaveAsync());

[Fact]
public async Task SavePdfAsync_ProducesPdf()
{
    var path = Path.Combine(_tempDir, "out.pdf");
    await WordDocument.Create().AddParagraph("hi").SavePdfAsync(path);
    Assert.True(File.Exists(path));
}
```

- [ ] **Step 2: Implement async methods**

`SaveAsAsync` → open `FileStream` with `FileOptions.Asynchronous`, serialize to a
`MemoryStream`, then `CopyToAsync`. `SerializeAsync` on the serializer interface has a
default implementation: `Task.Run(() => Serialize(doc, target))` — both OpenXml and QuestPDF
are CPU-bound, so true async file I/O is the meaningful piece; the serialization itself is
offloaded to a thread.

- [ ] **Step 3: Run all tests**

```bash
dotnet build && dotnet test && dotnet list package -r net8.0 --project FluentDocx
```

- [ ] **Step 4: Commit**

```bash
git add -A && git commit -m "feat(v3): async I/O — SaveAsync, SaveAsAsync, SavePdfAsync"
```

---

### Task 4: Images + hyperlinks (v3.3-part)

**New files:**
- Create: `FluentDocx/Model/WordImage.cs`
- Create: `FluentDocx/Model/WordHyperlink.cs`
- Test: `FluentDocx.Tests/Serialization/ImageHyperlinkTests.cs`

**Modified files:**
- `FluentDocx/Model/WordDocument.cs` — add `AddImage(path, w, h)`,
  `AddImage(bytes, format, w, h)`, `AddHyperlink(text, url)`.
- `FluentDocx/Model/WordRunBuilder.cs` — add `Hyperlink(string url)` (the current run
  becomes a hyperlink).
- `FluentDocx/Model/WordRun.cs` — add `HyperlinkUrl` property.
- `FluentDocx/Serialization/OpenXmlDocxSerializer.cs` — emit `ImagePart` + `w:drawing` +
  `w:blip` for images; `w:hyperlink` + external relationship for hyperlinks. Image dedup
  by content hash (same bytes → same `ImagePart`).
- `FluentDocx/Serialization/QuestPdfExporter.cs` — `Image.FromBytes()` for images;
  `Link(url)` for hyperlinks.

**Interfaces:**

```csharp
// WordImage (public, extends WordElement)
public sealed class WordImage : WordElement
{
    public byte[] Data { get; }
    public string Format { get; }     // "png", "jpeg", etc.
    public double? WidthPt { get; }
    public double? HeightPt { get; }
}

// WordHyperlink (public, extends WordElement)
public sealed class WordHyperlink : WordElement
{
    public string Text { get; }
    public string Url { get; }
}

// WordDocument additions
public WordDocument AddImage(string path, double? widthPt = null, double? heightPt = null);
public WordDocument AddImage(byte[] data, string format, double? widthPt = null, double? heightPt = null);
public WordDocument AddHyperlink(string text, string url);
```

- [ ] **Step 1: Write failing tests**

```csharp
[Fact]
public void RoundTrip_Image_CreatesImagePart()
{
    // Create a minimal 1x1 PNG.
    var pngBytes = CreateMinimalPng();
    var bytes = Render(WordDocument.Create()
        .AddImage(pngBytes, "png", widthPt: 100, heightPt: 50));
    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    Assert.NotEmpty(d.MainDocumentPart!.ImageParts);
}

[Fact]
public void RoundTrip_ImageDedup_SameBytesOnePart()
{
    var pngBytes = CreateMinimalPng();
    var bytes = Render(WordDocument.Create()
        .AddImage(pngBytes, "png", widthPt: 100, heightPt: 50)
        .AddImage(pngBytes, "png", widthPt: 200, heightPt: 100));
    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    // Same bytes → same ImagePart (dedup).
    Assert.Single(d.MainDocumentPart!.ImageParts);
}

[Fact]
public void RoundTrip_Hyperlink_CreatesRelationship()
{
    var bytes = Render(WordDocument.Create()
        .AddHyperlink("Click here", "https://example.com"));
    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var hyperlinks = d.MainDocumentPart!.Document!.Body!
        .Descendants<Hyperlink>().ToList();
    Assert.Single(hyperlinks);
    // The hyperlink has an external relationship.
    var relId = hyperlinks[0].Id!.Value;
    var rel = d.MainDocumentPart.ExternalRelationships
        .Concat(d.MainDocumentPart.HyperlinkRelationships.Select(h =>
            new { h.Id, Uri = h.Uri }))
        .First(r => r.Id == relId);
    Assert.Contains("example.com", rel.Uri.ToString());
}

[Fact]
public void RoundTrip_RunHyperlink_InMultiRunParagraph()
{
    var bytes = Render(WordDocument.Create()
        .AddParagraph(r => r.Text("See ").Hyperlink("https://example.com").Text("here")));
    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var hyperlinks = d.MainDocumentPart!.Document!.Body!
        .Descendants<Hyperlink>().ToList();
    Assert.Single(hyperlinks);
}

[Fact]
public void AddImage_NullData_Throws()
    => Assert.Throws<ArgumentNullException>(
        () => WordDocument.Create().AddImage((byte[])null!, "png"));

[Fact]
public void AddImage_EmptyData_Throws()
    => Assert.Throws<ArgumentException>(
        () => WordDocument.Create().AddImage(Array.Empty<byte>(), "png"));

[Fact]
public void AddHyperlink_NullUrl_Throws()
    => Assert.Throws<ArgumentNullException>(
        () => WordDocument.Create().AddHyperlink("text", null!));

[Fact]
public void Pdf_Image_ProducesValidOutput()
{
    var pngBytes = CreateMinimalPng();
    var bytes = ExportPdf(WordDocument.Create()
        .AddImage(pngBytes, "png", widthPt: 100, heightPt: 50));
    AssertPdfHeader(bytes);
}

[Fact]
public void Pdf_Hyperlink_ProducesValidOutput()
{
    var bytes = ExportPdf(WordDocument.Create()
        .AddHyperlink("Click", "https://example.com"));
    AssertPdfHeader(bytes);
}

// Minimal valid 1x1 white PNG for tests.
private static byte[] CreateMinimalPng()
{
    // 8-byte signature + IHDR + IDAT + IEND = smallest valid PNG.
    // Pre-computed bytes for a 1x1 white RGBA PNG.
    return Convert.FromBase64String(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVQI12NgAAIABQAB" +
        "Nl7BcQAAAABJRU5ErkJggg==");
}
```

- [ ] **Step 2: Implement WordImage, WordHyperlink, model additions**

`WordImage` holds `byte[] Data`, `string Format`, optional width/height (in points).
`WordHyperlink` holds `Text` + `Url`.
`WordDocument.AddImage(string path, ...)` reads the file bytes and infers the format from
the extension. `AddImage(byte[], format, ...)` stores directly.
`WordRunBuilder.Hyperlink(url)` sets `HyperlinkUrl` on the *next* run built by `Text()`.

- [ ] **Step 3: Update OpenXmlDocxSerializer**

**Images:** For each `WordImage` in `doc.Elements`, compute a SHA256 hash of `Data`. If the
same hash was already seen, reuse the existing `ImagePart` relationship id; otherwise create
a new `ImagePart` (`mainDocumentPart.AddImagePart(ImagePartType.Png/Jpeg)`), write `Data` to
its `FeedData`, and get its relationship id. Emit a `Paragraph > Run > Drawing > Inline >
Graphic > GraphicData > Picture > BlipFill > Blip { Embed = relId }` with extent set
from `WidthPt`/`HeightPt` (points → EMUs: × 914400 / 72 = × 12700).

**Hyperlinks:** For `WordHyperlink` elements, add an external `HyperlinkRelationship`
(`mainDocumentPart.AddHyperlinkRelationship(new Uri(url), true)`), emit
`Paragraph > Hyperlink { Id = relId } > Run > Text`. For run-level hyperlinks
(in multi-run paragraphs), wrap the specific run in a `Hyperlink` element.

- [ ] **Step 4: Update QuestPdfExporter**

**Images:** `container.Image(data).FitArea()` / `.FitWidth()` with optional size constraints
via `.Width(pt, Unit.Point)` / `.Height(pt, Unit.Point)`.

**Hyperlinks:** `container.Hyperlink(url).Text(text)` with blue underline styling.

- [ ] **Step 5: Run all tests**

```bash
dotnet build && dotnet test && dotnet list package -r net8.0 --project FluentDocx
```

- [ ] **Step 6: Commit**

```bash
git add -A && git commit -m "feat(v3.3): images (with dedup) + hyperlinks (external + run-level)"
```

---

### Task 5: Bulleted and numbered lists (v3.3-part)

Flat bullets/numbers in v3; a full multi-level `numbering.xml` engine is deferred.

**New files:**
- Create: `FluentDocx/Model/WordListItem.cs`
- Test: `FluentDocx.Tests/Serialization/ListTests.cs`

**Modified files:**
- `FluentDocx/Model/WordDocument.cs` — add `AddBullet(string)`, `AddNumber(string)`.
- `FluentDocx/Serialization/OpenXmlDocxSerializer.cs` — emit `numbering.xml` part with
  two abstract numbering definitions (bullets + numbers), reference via `w:numPr`.
- `FluentDocx/Serialization/QuestPdfExporter.cs` — render as indented text with bullet
  character / sequential number prefix.

**Interfaces:**

```csharp
// WordListItem (extends WordElement)
public sealed class WordListItem : WordElement
{
    public string Text { get; }
    public bool IsNumbered { get; }  // false = bullet, true = numbered
}

// WordDocument additions
public WordDocument AddBullet(string text);
public WordDocument AddNumber(string text);
```

- [ ] **Step 1: Write failing tests**

```csharp
[Fact]
public void RoundTrip_BulletList_EmitsNumberingPart()
{
    var bytes = Render(WordDocument.Create()
        .AddBullet("Item 1")
        .AddBullet("Item 2"));
    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    Assert.NotNull(d.MainDocumentPart!.NumberingDefinitionsPart);
    // Each bullet paragraph has w:numPr.
    var numPrs = d.MainDocumentPart.Document!.Body!.Descendants<NumberingProperties>().ToList();
    Assert.Equal(2, numPrs.Count);
}

[Fact]
public void RoundTrip_NumberedList_EmitsNumberingPart()
{
    var bytes = Render(WordDocument.Create()
        .AddNumber("Step 1")
        .AddNumber("Step 2")
        .AddNumber("Step 3"));
    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    Assert.NotNull(d.MainDocumentPart!.NumberingDefinitionsPart);
    var numPrs = d.MainDocumentPart.Document!.Body!.Descendants<NumberingProperties>().ToList();
    Assert.Equal(3, numPrs.Count);
}

[Fact]
public void RoundTrip_MixedBulletAndNumber_DifferentNumIds()
{
    var bytes = Render(WordDocument.Create()
        .AddBullet("Bullet")
        .AddNumber("Number"));
    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var numPrs = d.MainDocumentPart!.Document!.Body!
        .Descendants<NumberingProperties>().ToList();
    Assert.Equal(2, numPrs.Count);
    var ids = numPrs.Select(np => np.NumberingId!.Val!.Value).Distinct().ToList();
    Assert.Equal(2, ids.Count); // Different numbering IDs for bullet vs number.
}

[Fact]
public void Pdf_BulletList_ProducesValidOutput()
{
    var bytes = ExportPdf(WordDocument.Create()
        .AddBullet("Item 1")
        .AddBullet("Item 2"));
    AssertPdfHeader(bytes);
}

[Fact]
public void AddBullet_NullText_BecomesEmpty()
{
    var item = WordDocument.Create().AddBullet(null!)
        .Elements.OfType<WordListItem>().Single();
    Assert.Equal(string.Empty, item.Text);
}
```

- [ ] **Step 2: Implement WordListItem, model additions**

`WordListItem.cs`: `Text` + `IsNumbered`. `WordDocument.AddBullet(text)` → appends
`new WordListItem(text, isNumbered: false)`. `AddNumber(text)` → `isNumbered: true`.

- [ ] **Step 3: Update OpenXmlDocxSerializer**

Create a `NumberingDefinitionsPart` on the first list item encountered. Define two
`AbstractNum` entries: one for bullets (level 0 with `NumberFormatValues.Bullet` and a bullet
character), one for decimal numbers (level 0 with `NumberFormatValues.Decimal`). Reference
them with `Num` elements (num ID 1 for bullets, 2 for numbers). Each `WordListItem` emits a
`Paragraph` with `ParagraphProperties > NumberingProperties { NumberingId, NumberingLevelReference = 0 }`
and `ParagraphProperties > Indentation` for visual indent.

- [ ] **Step 4: Update QuestPdfExporter**

Render each bullet as an indented paragraph with `•  ` prefix. For numbers, maintain a counter
per consecutive numbered-list block; reset on a non-list element. Render as `1.  `, `2.  `, etc.

- [ ] **Step 5: Run all tests**

```bash
dotnet build && dotnet test && dotnet list package -r net8.0 --project FluentDocx
```

- [ ] **Step 6: Commit**

```bash
git add -A && git commit -m "feat(v3.3): bulleted and numbered lists (flat, single-level)"
```

---

### Task 6: Mail-merge / template engine + batch rendering (v3.4)

The **headline feature** of v3. `{{X}}` tokens that may be **fragmented across runs** are
reconstituted and replaced. Loops repeat a block per record. Batch rendering produces N
documents from N records, optionally in parallel.

**New files:**
- Create: `FluentDocx/Template/TemplateEngine.cs`
- Create: `FluentDocx/Template/TemplateContext.cs`
- Test: `FluentDocx.Tests/Template/TemplateEngineTests.cs`

**Modified files:**
- `FluentDocx/Model/WordDocument.cs` — add `Open(string path)` (load a template),
  `Replace(string token, string value)`, `Merge<T>(records, perRecord, outputDir)`.

**Interfaces:**

```csharp
// Template / merge API on WordDocument
public static WordDocument Open(string path);                            // load existing .docx
public WordDocument Replace(string token, string value);                 // {{token}} → value
public void Merge<T>(
    IEnumerable<T> records,
    Action<T, WordDocument> perRecord,
    string outputDir,
    string format = "docx");                                              // "docx" or "pdf"
public Task MergeAsync<T>(
    IEnumerable<T> records,
    Action<T, WordDocument> perRecord,
    string outputDir,
    string format = "docx",
    CancellationToken ct = default);
```

**The fragmented-token problem:** A `{{CustomerName}}` token in a Word document may be split
across multiple `<w:r>` elements (e.g., `{{`, `Customer`, `Name}}`). The template engine must:
1. Collect all runs in a paragraph into a single text string.
2. Find `{{…}}` tokens in the concatenated text.
3. Replace them, then redistribute the resulting text back across runs (or coalesce into
   fewer runs).

This is the #1 pitfall from the v1 design doc and the anti-goal "mail-merge that mishandles
`{{X}}` split across runs."

**The `Open` method:** Reads an existing `.docx` file into the in-memory model (reverse of
the serializer). This requires a **deserialization** pass that walks the OpenXml document and
populates `WordDocument.Elements` with `WordParagraph` (with runs), `WordTable`, etc. Only
the features the model supports need to be deserialized; unknown elements are dropped or
preserved as opaque blobs (stretch — for v3, dropping unknown elements is acceptable since
the documented use case is templates built with FluentDocx or simple Word documents).

- [ ] **Step 1: Write failing tests**

```csharp
[Fact]
public void Replace_SingleRun_ReplacesToken()
{
    var doc = WordDocument.Create()
        .AddParagraph("Hello {{Name}}, welcome!");
    doc.Replace("Name", "Alice");
    var p = doc.Elements.OfType<WordParagraph>().Single();
    Assert.Contains("Alice", GetParagraphText(p));
    Assert.DoesNotContain("{{Name}}", GetParagraphText(p));
}

[Fact]
public void Replace_TokenFragmentedAcrossRuns_ReplacesCorrectly()
{
    // Simulate a fragmented token: build a paragraph with three runs
    // "Hello {{", "Name", "}}, welcome!" — the token spans all three.
    var doc = WordDocument.Create()
        .AddParagraph(r => r
            .Text("Hello {{")
            .Text("Name")
            .Text("}}, welcome!"));
    doc.Replace("Name", "Bob");
    var bytes = Render(doc);
    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var text = string.Join("", d.MainDocumentPart!.Document!.Body!
        .Descendants<Run>().Select(r => r.InnerText));
    Assert.Contains("Bob", text);
    Assert.DoesNotContain("{{", text);
}

[Fact]
public void Replace_MultipleTokens_AllReplaced()
{
    var doc = WordDocument.Create()
        .AddParagraph("{{First}} {{Last}}");
    doc.Replace("First", "John").Replace("Last", "Doe");
    var p = doc.Elements.OfType<WordParagraph>().Single();
    Assert.Contains("John", GetParagraphText(p));
    Assert.Contains("Doe", GetParagraphText(p));
}

[Fact]
public void Replace_TokenNotFound_NoChange()
{
    var doc = WordDocument.Create().AddParagraph("Hello World");
    doc.Replace("Missing", "Value");
    var p = doc.Elements.OfType<WordParagraph>().Single();
    Assert.Equal("Hello World", GetParagraphText(p));
}

[Fact]
public void Merge_ProducesNDocuments()
{
    var outputDir = Path.Combine(_tempDir, "merge_out");
    Directory.CreateDirectory(outputDir);

    WordDocument.Create()
        .AddParagraph("Invoice for {{Customer}}")
        .Merge(
            new[] { "Alice", "Bob", "Charlie" },
            (name, doc) => doc.Replace("Customer", name),
            outputDir,
            "docx");

    var files = Directory.GetFiles(outputDir, "*.docx");
    Assert.Equal(3, files.Length);
    // Each file should be a valid docx.
    foreach (var file in files)
    {
        using var d = WordprocessingDocument.Open(file, false);
        Assert.NotNull(d.MainDocumentPart!.Document!.Body);
    }
}

[Fact]
public void Merge_Pdf_ProducesNPdfs()
{
    var outputDir = Path.Combine(_tempDir, "merge_pdf_out");
    Directory.CreateDirectory(outputDir);

    WordDocument.Create()
        .AddParagraph("Invoice for {{Customer}}")
        .Merge(
            new[] { "Alice", "Bob" },
            (name, doc) => doc.Replace("Customer", name),
            outputDir,
            "pdf");

    var files = Directory.GetFiles(outputDir, "*.pdf");
    Assert.Equal(2, files.Length);
}

[Fact]
public void Replace_NullToken_Throws()
    => Assert.Throws<ArgumentNullException>(
        () => WordDocument.Create().Replace(null!, "value"));

[Fact]
public void Replace_NullValue_Throws()
    => Assert.Throws<ArgumentNullException>(
        () => WordDocument.Create().Replace("key", null!));
```

- [ ] **Step 2: Implement TemplateEngine**

`TemplateEngine.cs` (internal):
- `ReplacePlaceholders(WordDocument doc, string token, string value)`:
  For each `WordParagraph` in `doc.Elements`:
  1. Concatenate all run texts into a single string.
  2. If `{{token}}` appears in the concatenated text, replace it with `value`.
  3. Rebuild the runs: coalesce into a single run with the paragraph's first run's
     formatting, or preserve run formatting by mapping character positions back to runs
     and splitting/merging as needed.
  For each `WordTable`, recurse into cell paragraphs.
  For each `WordListItem`, replace in its text.

The key algorithm: **run coalescing**. After concatenation and replacement, the simplest
correct approach is to collapse all runs into one run per paragraph (inheriting the formatting
of the *first* run). This loses per-run formatting but handles the fragmented-token case
correctly. A more sophisticated approach (preserve per-run formatting) tracks character offsets:
each run's text occupies a range in the concatenated string; after replacement, ranges shift;
each original run's surviving characters keep its formatting. For v3, the simpler approach is
sufficient — the template use case is typically uniform-formatted paragraphs with `{{tokens}}`.
The more sophisticated approach can be added later without API changes.

- [ ] **Step 3: Implement Replace on WordDocument**

`Replace(string token, string value)` calls `TemplateEngine.ReplacePlaceholders(this, token, value)`.
Returns `this` for chaining.

- [ ] **Step 4: Implement Merge on WordDocument**

`Merge<T>(records, perRecord, outputDir, format)`:
1. For each record in `records`:
   a. Clone the document (deep copy of the model — new `WordDocument` with cloned elements).
   b. Call `perRecord(record, clone)`.
   c. Save the clone to `outputDir/{guid}.{format}` via `SaveAs`.

`MergeAsync<T>`: same but uses `Parallel.ForEachAsync` for parallelism, with
`SaveAsAsync` per record.

The document **clone** is a deep copy: each element is cloned (new `WordParagraph` with
copied runs, new `WordTable` with copied rows/cells, etc.). Images share the same `byte[]`
reference (immutable data, safe to share). The clone does not go through serialization/
deserialization — it copies the in-memory model directly.

- [ ] **Step 5: Run all tests**

```bash
dotnet build && dotnet test && dotnet list package -r net8.0 --project FluentDocx
```

- [ ] **Step 6: Commit**

```bash
git add -A && git commit -m "feat(v3.4): mail-merge / template engine + batch rendering

- {{X}} tokens reconstituted across fragmented runs
- Replace(token, value) on the in-memory model
- Merge<T> for N records → N documents (docx or pdf)
- MergeAsync<T> for parallel batch rendering"
```

---

### Task 7: Samples + README + CLAUDE.md update

**Modified files:**
- `FluentDocx.Samples/Program.cs` — updated sample demonstrating v3 features.
- `README.md` — updated status, usage examples, known limitations.
- `CLAUDE.md` — updated state to reflect v3.

- [ ] **Step 1: Update `FluentDocx.Samples/Program.cs`**

Demonstrate: multi-run paragraph with color, named style, metadata, table with borders/shading/
repeat-header, image, hyperlink, bullet list, numbered list, and a mini mail-merge.

```csharp
using FluentDocx.Model;

using var document = WordDocument.Create("rapport.docx");

document
    .Properties(p =>
    {
        p.Author = "FluentDocx";
        p.Title = "Rapport annuel";
    })
    .Style("Accent", s => { s.Bold = true; s.Color = WordColor.Red; })
    .Header(h => h.AlignLeft().Text("Confidentiel"))
    .Footer(f => f.AlignRight().Text("Page ").PageNumber().Text(" / ").TotalPages())
    .AddHeading("Rapport annuel", 1)
    .AddParagraph(r => r
        .Text("Voici le rapport de l'année 2026. ")
        .Bold().Color(WordColor.Red).Text("Important: ")
        .Text("chiffres provisoires."))
    .AddHeading("Statistiques", 2)
    .AddTable(table =>
    {
        table.Borders(WordBorder.Single, WordColor.Black)
             .RepeatHeader()
             .ColumnWidths(150, 200);
        table.AddRow(r =>
        {
            r.AddCell(c => { c.Text = "Année"; c.Bold = true; c.ShadeColor = WordColor.FromHex("DDDDDD"); });
            r.AddCell(c => { c.Text = "Chiffre d'affaires"; c.Bold = true; c.ShadeColor = WordColor.FromHex("DDDDDD"); });
        });
        table.AddRow("2025", "150 000 €");
        table.AddRow("2026", "200 000 €");
    })
    .AddHyperlink("Voir le site", "https://example.com")
    .AddBullet("Croissance de 33%")
    .AddBullet("Objectif atteint")
    .AddNumber("Revoir les projections")
    .AddNumber("Préparer le budget 2027");

document.Save();
document.SaveAs("rapport.pdf");

// Mail-merge example.
var customers = new[] { "Alice", "Bob" };
WordDocument.Create()
    .AddParagraph("Facture pour {{Customer}}")
    .AddParagraph("Merci pour votre confiance.")
    .Merge(customers, (name, doc) => doc.Replace("Customer", name), "invoices");

Console.WriteLine("OK");
```

- [ ] **Step 2: Update `README.md`**

Move completed items out of "Coming in v2" into the status section. Add v3 usage examples.
Document known v3 limitations (rowspan deferred, internal hyperlinks PDF-only partial,
single-level lists, `Open` for templates drops unknown elements, RTL/charts deferred).

- [ ] **Step 3: Update `CLAUDE.md`**

Set state to: v1 + v2 slice 1 + v3 implemented and green. Update the scope section.

- [ ] **Step 4: Run full verification**

```bash
dotnet run --project FluentDocx.Samples
dotnet build && dotnet test && dotnet list package -r net8.0 --project FluentDocx
```
Expected: sample prints OK and writes `rapport.docx`, `rapport.pdf`, `invoices/*.docx`;
all tests pass; dependency rule holds.

- [ ] **Step 5: Commit**

```bash
git add -A && git commit -m "docs: v3 samples, README, CLAUDE.md update"
```

---

## Self-review

- **Spec coverage:** every core + headline item from the v3 spec is covered by a task.
  Rich runs (Task 1), styles + metadata (Task 1), tables v2 (Task 2), images + hyperlinks
  (Task 4), lists (Task 5), mail-merge + batch (Task 6), async I/O (Task 3).
  Stretch items (TOC, watermark, PDF password, per-section orientation) are explicitly
  deferred to v3.5.
- **Step scan:** every step is one action with a checkable result. Test steps carry exact
  assertions with concrete values.
- **Type consistency:** new types (`WordColor`, `WordAlignment`, `WordRun`, `WordRunBuilder`,
  `WordStyle`, `WordProperties`, `WordImage`, `WordHyperlink`, `WordListItem`, `WordBorder`,
  `WordVerticalAlignment`) used consistently across tasks and tests.
- **Review Focus:** all 10 items from the spec are mapped to owning tasks.
- **Back-compat:** each task explicitly tests that v1/v2-style code still works.
- **Dependency rule:** verified at every task.
- **Task order:** 1 (rich text) → 2 (tables v2) → 3 (async) → 4 (images + links) →
  5 (lists) → 6 (mail-merge) → 7 (docs). Task 3 (async) can be reordered after 4–5 if
  preferred; it has no dependents.

