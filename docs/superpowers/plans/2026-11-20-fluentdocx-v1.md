# FluentDocx v1 (build-from-zero) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build FluentDocx v1 — a fluent .NET 8/9/10 library that creates Word `.docx` (Open XML SDK) and exports `.pdf` (QuestPDF) from an in-memory document model, covering the "build from zero" use case.

**Architecture:** An in-memory document model (`WordDocument` + elements) is the source of truth. Two serializers consume it: `IDocxSerializer` → `DocumentFormat.OpenXml` → `.docx`, and `IPdfExporter` → `QuestPDF` → `.pdf`. The public API is fluent and never exposes Open XML SDK or QuestPDF types. Paragraphs are internally run-based (each paragraph emits one or more OOXML runs) so a future v2 template engine (fragmented `{{X}}` runs) stays additive.

**Tech Stack:** C# / .NET 8/9/10 (multi-target `net8.0;net9.0;net10.0`). Dependencies: `DocumentFormat.OpenXml` (MIT), `QuestPDF` (community license, free under $1M annual revenue). Tests: xUnit.

**Spec:** `docs/superpowers/specs/2026-11-20-fluentdocx-design.md`

## Global Constraints

- TFMs: `net8.0;net9.0;net10.0` on the class library.
- Allowed dependencies ONLY: `DocumentFormat.OpenXml` (pinned `3.5.1`, confirm latest at scaffold) and `QuestPDF` (pinned `2026.9.2`, confirm latest at scaffold). No other `PackageReference`.
- No paid NuGet package. No external system binary (no LibreOffice/`soffice`, no Word/COM).
- Public API surface must NOT leak `DocumentFormat.OpenXml.*` or `QuestPDF.*` types.
- "Zero binary" = no install-time system binary; bundling a font as a package resource is allowed.
- Package license: MIT. I/O is synchronous in v1.
- Test framework: xUnit (builder's call).
- Verify the dependency rule after any change: `dotnet list package -r net8.0` must list only OpenXml + QuestPDF (plus test-only packages in the test project).

## Review Focus

Failure modes the spec implies but whose tests must be written explicitly:

1. **Ragged table rows** — rows with different cell counts. Expected: the table normalizes every row to the max column count (empty cells padded); never a malformed/zero-column doc. → Task 3.
2. **XML metacharacters / non-ASCII / newlines in text** — `&`, `<`, `>`, quotes, `{{}}`, accents, emoji, `\n`. Expected: text survives a round-trip exactly (DOCX re-opened yields the same string); the PDF shows it, not escaped garbage. → Task 3 (DOCX) and Task 4 (PDF).
3. **Heading level out of range** — `AddHeading(x, 0)`, negative, or `> 9`. Expected: `ArgumentOutOfRangeException` for levels outside `1..9`. → Task 2.
4. **Empty / null inputs** — empty cell/paragraph text is allowed (empty run); `Create(null)` path and `SaveAs(null)` must throw `ArgumentNullException`. → Task 2 and Task 5.
5. **Save contract edges** — `Save()` with no stored path throws `InvalidOperationException`; `SaveAs`/`SavePdf` with an unrecognized extension throw `ArgumentException`. → Task 5.

---

### Task 1: Scaffold solution, projects, dependencies

**Files:**
- Create: `FluentDocx.sln`
- Create: `FluentDocx/FluentDocx.csproj`
- Create: `FluentDocx.Tests/FluentDocx.Tests.csproj`
- Create: `FluentDocx.Samples/FluentDocx.Samples.csproj`
- Create: `.gitignore`, `LICENSE` (MIT)

**Interfaces:**
- Produces: a buildable solution with three projects and the two allowed `PackageReference`s, plus a `git` repo.

- [ ] **Step 1: Initialize git**

```bash
git init && git add -A && git commit -m "chore: initial commit"
```

- [ ] **Step 2: Create the solution and projects**

```bash
dotnet new sln -n FluentDocx
dotnet new classlib -n FluentDocx -o FluentDocx --framework net8.0
dotnet new xunit  -n FluentDocx.Tests -o FluentDocx.Tests
dotnet new console -n FluentDocx.Samples -o FluentDocx.Samples
dotnet sln add FluentDocx FluentDocx.Tests FluentDocx.Samples
```

- [ ] **Step 3: Configure the class library csproj** (multi-target + package metadata + the two deps)

`FluentDocx/FluentDocx.csproj`:
```xml
<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <TargetFrameworks>net8.0;net9.0;net10.0</TargetFrameworks>
    <Nullable>enable</Nullable>
    <ImplicitUsings>enable</ImplicitUsings>
    <PackageLicenseExpression>MIT</PackageLicenseExpression>
    <PackageId>FluentDocx</PackageId>
    <RootNamespace>FluentDocx</RootNamespace>
  </PropertyGroup>
  <ItemGroup>
    <PackageReference Include="DocumentFormat.OpenXml" Version="3.5.1" />
    <PackageReference Include="QuestPDF" Version="2026.9.2" />
  </ItemGroup>
</Project>
```
At scaffold, confirm both versions resolve; bump to the latest if a newer one exists (note it in the plan).

- [ ] **Step 4: Wire project references**

`FluentDocx.Tests` and `FluentDocx.Samples` reference `FluentDocx`. Add `xunit` + `xunit.runner.visualstudio` to the test project.

- [ ] **Step 5: Build green + verify deps**

Run: `dotnet build` then `dotnet list package -r net8.0 --project FluentDocx`
Expected: build succeeds; only `DocumentFormat.OpenXml` + `QuestPDF` appear.

- [ ] **Step 6: Commit**

```bash
git add -A && git commit -m "chore: scaffold solution, projects, dependencies"
```

---

### Task 2: Document model + fluent API

**Files:**
- Create: `FluentDocx/Model/WordDocument.cs`
- Create: `FluentDocx/Model/WordElement.cs`
- Create: `FluentDocx/Model/WordParagraph.cs`
- Create: `FluentDocx/Model/WordTable.cs`
- Create: `FluentDocx/Model/WordRow.cs`
- Create: `FluentDocx/Model/WordCell.cs`
- Test: `FluentDocx.Tests/Model/WordDocumentTests.cs`

**Interfaces:**
- Produces (exact public shapes later tasks depend on):
  ```csharp
  public sealed class WordDocument : IDisposable
  {
      public static WordDocument Create();
      public static WordDocument Create(string path);           // null → ArgumentNullException
      public WordDocument AddHeading(string text, int level = 1); // level outside 1..9 → ArgumentOutOfRangeException
      public WordDocument AddParagraph(string text);
      public WordDocument AddParagraph(Action<WordParagraph> configure); // formatting path
      public WordDocument AddTable(Action<WordTable> configure);
      public void Save();            // defined in Task 5
      public void SaveAs(string path);
      public void SavePdf(string path);
      public IReadOnlyList<WordElement> Elements { get; }       // for tests + serializers
  }
  public abstract class WordElement { }
  public sealed class WordParagraph : WordElement
  {
      public string Text { get; set; } = "";
      public int? HeadingLevel { get; set; }
      public bool Bold { get; set; }
      public bool Italic { get; set; }
      public double? FontSize { get; set; }
      public string? FontName { get; set; }
      // fluent helpers return this: Text(string), Bold(), Italic(), FontSize(double), FontName(string)
  }
  public sealed class WordTable : WordElement { public IReadOnlyList<WordRow> Rows { get; } public WordRow AddRow(params string[] cells); }
  public sealed class WordRow { public IReadOnlyList<WordCell> Cells { get; } }
  public sealed class WordCell { public string Text { get; set; } = ""; public bool Bold { get; set; } }
  ```
- Consumes: nothing (foundational).

- [ ] **Step 1: Write failing tests**

`WordDocumentTests.cs` — assert the fluent chain builds the model:
```csharp
[Fact]
public void FluentChain_BuildsExpectedModel()
{
    var doc = WordDocument.Create()
        .AddHeading("Rapport annuel", 1)
        .AddParagraph("Voici le rapport.")
        .AddTable(t => t.AddRow("Année", "CA").AddRow("2025", "150 000 €"));

    var p = Assert.Single(doc.Elements.OfType<WordParagraph>()).WithProperty(x => x.HeadingLevel, 1);
    Assert.Collection(doc.Elements,
        e => Assert.IsType<WordParagraph>(e),
        e => Assert.IsType<WordParagraph>(e),
        e => Assert.IsType<WordTable>(e));
    var tbl = Assert.Single(doc.Elements.OfType<WordTable>());
    Assert.Equal(2, tbl.Rows.Count);
    Assert.Equal("CA", tbl.Rows[0].Cells[1].Text);
}

[Theory]
[InlineData(0)][InlineData(-1)][InlineData(10)]
public void AddHeading_InvalidLevel_Throws(int level)
    => Assert.Throws<ArgumentOutOfRangeException>(() => WordDocument.Create().AddHeading("x", level));

[Fact]
public void Create_NullPath_Throws() => Assert.Throws<ArgumentNullException>(() => WordDocument.Create(null!));
```
(Note the helper `WithProperty` — either use `FluentAssertions` or write the assertions directly with `Assert.True(p.HeadingLevel == 1)`. Keep one assertion style across the file.)

- [ ] **Step 2: Run to verify it fails**

Run: `dotnet test --filter "FullyQualifiedName~WordDocumentTests"`
Expected: FAIL (types not defined).

- [ ] **Step 3: Implement the model + fluent API**

`WordDocument` holds `List<WordElement>` and a nullable stored path. `AddHeading` validates `level in 1..9` else `ArgumentOutOfRangeException`. `AddTable` runs `configure` on a new `WordTable` then appends it. `Create(string)` stores the path and throws `ArgumentNullException` on null.

- [ ] **Step 4: Run to verify it passes**

Run: `dotnet test --filter "FullyQualifiedName~WordDocumentTests"`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add -A && git commit -m "feat: document model and fluent API"
```

---

### Task 3: DOCX serializer (Open XML SDK) + round-trip

**Files:**
- Create: `FluentDocx/Serialization/IDocxSerializer.cs`
- Create: `FluentDocx/Serialization/OpenXmlDocxSerializer.cs`
- Test: `FluentDocx.Tests/Serialization/OpenXmlDocxSerializerTests.cs`

**Interfaces:**
- Consumes: `WordDocument`, `WordParagraph`, `WordTable`, `WordRow`, `WordCell` (Task 2).
- Produces:
  ```csharp
  public interface IDocxSerializer { void Serialize(WordDocument doc, Stream target); }
  public sealed class OpenXmlDocxSerializer : IDocxSerializer { /* ... */ }
  ```
- Headings emit `w:pStyle` `Heading1..Heading9`; tables emit `w:tbl` with `w:tblGrid` sized to the max cell count.

- [ ] **Step 1: Write failing tests** (round-trip via `DocumentFormat.OpenXml` to assert content)

```csharp
[Fact]
public void RoundTrip_PreservesParagraphAndHeading()
{
    var bytes = Render(WordDocument.Create()
        .AddHeading("Titre", 1).AddParagraph("Corps"));
    using var d = Document.Open(new MemoryStream(bytes));
    var paras = d.MainDocumentPart.Document.Body?.Elements.Where(e => e is Paragraph).ToList();
    Assert.Equal(2, paras!.Count);
    Assert.Contains("Corps", paras[1].InnerText());
}

[Fact]
public void RoundTrip_SpecialCharacters_Exact()
{
    const string s = "A & B <c> \"d\" {{X}} é 100% 😀";
    var bytes = Render(WordDocument.Create().AddParagraph(s));
    using var d = Document.Open(new MemoryStream(bytes));
    Assert.Contains(s, d.MainDocumentPart.Document.Body!.Elements.OfType<Paragraph>().Select(p => p.InnerText()));
}

[Fact]
public void RaggedRows_NormalizeToMaxColumns()
{
    var bytes = Render(WordDocument.Create().AddTable(t => t.AddRow("a","b","c").AddRow("x")));
    using var d = Document.Open(new MemoryStream(bytes));
    var table = Assert.Single(d.MainDocumentPart.Document.Body!.Elements.OfType<Tbl>());
    Assert.All(table.Elements.OfType<TableRow>(), r => Assert.Equal(3, r.Descendants<Cell>().Count()));
}

[Fact]
public void EmptyCell_ProducesEmptyRun_NotCrash()
{
    var bytes = Run(WordDocument.Create().AddTable(t => t.AddRow("", "ok")));
    Assert.NotEmpty(bytes);
}
```
`Render(WordDocument)` / `Run(WordDocument)` are small test helpers that serialize to a `MemoryStream` and return `byte[]`.

- [ ] **Step 2: Run to verify it fails**

Run: `dotnet test --filter "FullyQualifiedName~OpenXmlDocxSerializerTests"`
Expected: FAIL (serializer not implemented).

- [ ] **Step 3: Implement `OpenXmlDocxSerializer`**

Walk `doc.Elements`; for each `WordParagraph` create a `Paragraph` (apply `Heading{level}` style + run formatting bold/italic/size/font); for each `WordTable` create `Table` with a `TableGrid` of `max` columns, each row padded with empty `Cell`s. Rely on the Open XML SDK to XML-escape text (do not hand-escape). Always emit runs (one per paragraph), keeping the model run-based.

- [ ] **Step 4: Run to verify it passes**

Run: `dotnet test --filter "FullyQualifiedName~OpenXmlDocxSerializerTests"`
Expected: PASS (round-trip exact, ragged rows padded, empty cell ok).

- [ ] **Step 5: Commit**

```bash
git add -A && git commit -m "feat: DOCX serializer with round-trip, ragged-row and escaping tests"
```

---

### Task 4: PDF serializer (QuestPDF) + smoke

**Files:**
- Create: `FluentDocx/Serialization/IPdfExporter.cs`
- Create: `FluentDocx/Serialization/QuestPdfExporter.cs`
- Test: `FluentDocx.Tests/Serialization/QuestPdfExporterTests.cs`

**Interfaces:**
- Consumes: `WordDocument` and model (Task 2).
- Produces:
  ```csharp
  public interface IPdfExporter { void Export(WordDocument doc, Stream target); }
  public sealed class QuestPdfExporter : IPdfExporter { /* QuestPDF Document */ }
  ```
- Headings render larger/bold; tables render as QuestPDF `Table` with the same ragged-row normalization.

- [ ] **Step 1: Write failing test** (smoke only — no PDF round-trip in v1)

```csharp
[Fact]
public void Export_ProducesValidPdf_ExpectedPages()
{
    var ms = new MemoryStream();
    new QuestPdfExporter().Export(WordDocument.Create()
        .AddHeading("Rapport", 1).AddParagraph("Corps")
        .AddTable(t => t.AddRow("A","B").AddRow("1","2")), ms);

    var bytes = ms.ToArray();
    Assert.True(bytes.Length > 0);
    Assert.True(bytes.AsSpan()[..4].SequenceEqual("%PDF".Select(c => (byte)c))); // PDF magic number
}
```

- [ ] **Step 2: Run to verify it fails**

Run: `dotnet test --filter "FullyQualifiedName~QuestPdfExporterTests"`
Expected: FAIL.

- [ ] **Step 3: Implement `QuestPdfExporter`**

Build a QuestPDF `Document` from the model: headings as larger/bold text, paragraphs as text, tables via `Container.TableAsync`/`Table` with ragged rows padded to max columns. Use QuestPDF's bundled default font (Lato); do not require an OS font. Write to `target` via `GeneratePdf`.

- [ ] **Step 4: Run to verify it passes**

Run: `dotnet test --filter "FullyQualifiedName~QuestPdfExporterTests"`
Expected: PASS (non-empty, `%PDF` header).

- [ ] **Step 5: Commit**

```bash
git add -A && git commit -m "feat: QuestPDF PDF exporter with smoke test"
```

---

### Task 5: Persistence — Save / SaveAs / SavePdf + routing

**Files:**
- Modify: `FluentDocx/Model/WordDocument.cs` (add the three methods + serializer wiring)
- Create: `FluentDocx/Serialization/Serializers.cs` (static factory for the two implementations, or DI-free wiring)
- Test: `FluentDocx.Tests/Serialization/PersistenceTests.cs`

**Interfaces:**
- Consumes: `IDocxSerializer`, `IPdfExporter` (Tasks 3–4).
- Produces: `Save()`, `SaveAs(string)`, `SavePdf(string)` on `WordDocument`.
  - `Save()` → writes to the path stored by `Create(path)`; if none, `InvalidOperationException`.
  - `SaveAs(path)` → route by extension: `.docx`/`.DOCX` → DOCX; `.pdf`/`.PDF` → PDF; else `ArgumentException`.
  - `SavePdf(path)` → force the PDF exporter.
  - `null` path → `ArgumentNullException`.

- [ ] **Step 1: Write failing tests**

```csharp
[Fact]
public void SaveAs_DocxExtension_ProducesDocx()
{
    var doc = WordDocument.Create().AddParagraph("hi");
    doc.SaveAs("out.docx");
    Assert.True(File.Exists("out.docx") && new FileInfo("out.docx").Length > 0);
}

[Fact]
public void SaveAs_PdfExtension_ProducesPdf()
{
    WordDocument.Create().AddParagraph("hi").SaveAs("out.pdf");
    Assert.True(File.Exists("out.pdf"));
}

[Fact]
public void Save_NoStoredPath_Throws()
    => Assert.Throws<InvalidOperationException>(() => WordDocument.Create().AddParagraph("x").Save());

[Theory]
[InlineData("out.txt")][InlineData("out")]
public void SaveAs_UnknownExtension_Throws(string p)
    => Assert.Throws<ArgumentException>(() => WordDocument.Create().AddParagraph("x").SaveAs(p));

[Fact]
public void SaveAs_NullPath_Throws()
    => Assert.Throws<ArgumentNullException>(() => WordDocument.Create().SaveAs(null!));
```
(Clean up temp files in a `Dispose`/`finally`.)

- [ ] **Step 2: Run to verify it fails**

Run: `dotnet test --filter "FullyQualifiedName~PersistenceTests"`
Expected: FAIL (methods not present / not wired).

- [ ] **Step 3: Implement persistence + routing**

Resolve the stored path for `Save()`; route by lowercased extension for `SaveAs`; throw per the contract. Instantiate the two serializers directly (no DI in v1).

- [ ] **Step 4: Run to verify it passes**

Run: `dotnet test --filter "FullyQualifiedName~PersistenceTests"`
Expected: PASS.

- [ ] **Step 5: Commit**

```bash
git add -A && git commit -m "feat: Save/SaveAs/SavePdf with extension routing and contract"
```

---

### Task 6: Samples + README

**Files:**
- Modify: `FluentDocx.Samples/Program.cs`
- Create: `README.md`

**Interfaces:**
- Consumes: the public v1 API (Tasks 2–5).

- [ ] **Step 1: Write the sample reproducing the spec's build-from-zero example**

`FluentDocx.Samples/Program.cs`:
```csharp
using FluentDocx;

using var document = WordDocument.Create("rapport.docx");
document
    .AddHeading("Rapport annuel", 1)
    .AddParagraph("Voici le rapport de l'année 2026.")
    .AddHeading("Statistiques", 2)
    .AddTable(table =>
    {
        table.AddRow("Année", "Chiffre d'affaires");
        table.AddRow("2025", "150 000 €");
        table.AddRow("2026", "200 000 €");
    });
document.Save();
document.SaveAs("rapport.pdf");
Console.WriteLine("OK");
```
Note: the spec's `Replace`/template example is **v2** — omit it here or comment it as not-yet-supported.

- [ ] **Step 2: Run the sample**

Run: `dotnet run --project FluentDocx.Samples`
Expected: prints `OK`; `rapport.docx` and `rapport.pdf` exist and are non-empty.

- [ ] **Step 3: Write README**

Install (`dotnet add package FluentDocx`), the build-from-zero snippet, the PDF export snippet, and the "independent, no paid, no binary" + allowed-deps note. Mark v2 features (images, sections, headers/footers, fields, lists, merge, templates, protection) as coming.

- [ ] **Step 4: Commit**

```bash
git add -A && git commit -m "docs: samples and README for v1"
```

---

## Self-review notes (done)

- **Spec coverage:** model + fluent API (Task 2), DOCX serialize + round-trip (Task 3), PDF export (Task 4), persistence/Save contract (Task 5), samples/README (Task 6). v2 features explicitly out of scope per spec.
- **Step scan:** every step is one action with a checkable result; test steps carry exact assertions with the spec's values.
- **Type consistency:** `WordDocument`/`WordParagraph`/`WordTable`/`WordRow`/`WordCell`, `IDocxSerializer`, `IPdfExporter` used identically across Tasks 2–5.
- **Review Focus:** each of the 5 failure modes is pinned to an owning task's tests (ragged rows, escaping → Task 3; heading range → Task 2; empty/null + save contract → Tasks 2 & 5).
- **Proportion:** plan length is moderate relative to a 3-project library; code blocks are signatures + assertions, not full bodies.
