# FluentDocx v2 (Sections / Headers / Footers / Fields) Test & Sample Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Add the test suite, sample, and README for the v2 slice (document-global
header/footer, `PAGE`/`NUMPAGES` fields, `AddSection()`), then commit the work. The v2
implementation already exists and builds green on net8/9/10 (36/36 v1 tests pass); this plan
pins it with tests and closes out the slice.

**Architecture:** The in-memory model is the source of truth; two serializers consume it
(`OpenXmlDocxSerializer` → `.docx`, `QuestPdfExporter` → `.pdf`). Because the implementation
is already written, tests here are **characterization tests**: they pin the behavior the
serializers already produce. A failing test means the *serializer* is wrong, so the fix goes in
the serializer, never by weakening the assertion. Header/footer *content* (`WordPageContent`,
items, alignment, last-call-wins) is `internal` — there is no `InternalsVisibleTo` — so it is
asserted by **re-opening the produced `.docx`**, the project's established philosophy.

**Tech Stack:** C# / .NET (`net8.0;net9.0;net10.0`). Tests: xUnit. DOCX re-open:
`DocumentFormat.OpenXml` `3.5.1`. PDF page-count: `UglyToad.PdfPig` (MIT, **test-only** — see
Task 4 and the flagged decision below).

**Spec:** `docs/superpowers/specs/2026-11-22-fluentdocx-v2-headers-footers-design.md`

## Global Constraints

- TFMs: `net8.0;net9.0;net10.0` on the class library.
- Library dependencies ONLY: `DocumentFormat.OpenXml` (pinned `3.5.1`) + `QuestPDF` (pinned
  `2026.9.2`). No other `PackageReference` **in the `FluentDocx` project**.
  Verify after any change: `dotnet list package -r net8.0 --project FluentDocx` shows only the two.
- Test-only packages are allowed in `FluentDocx.Tests` (it already carries xunit + coverlet);
  see Task 4 for the one addition this plan makes and why.
- No paid NuGet package. No external system binary. Public API must not leak
  `DocumentFormat.OpenXml.*` or `QuestPDF.*` types.
- The v1 public API is unchanged; `WordDocument.Elements` stays a flat
  `IReadOnlyList<WordElement>`. Tests must not assume `InternalsVisibleTo`.
- Commit messages end with: `Co-Authored-By: Claude Code <noreply@anthropic.com>`.

## Review Focus

The spec's own review-focus items (its "Review focus" section) mapped to the task that pins
each. Every item is covered; nothing is left untested.

1. **Field round-trip (DOCX)** — a footer with `PageNumber()`/`TotalPages()` re-opened yields
   field-code instructions `PAGE`/`NUMPAGES` in the footer part. → Task 3.
2. **Header/footer parts present (DOCX)** — a doc with header + footer re-opened has a
   `HeaderPart` and a `FooterPart` containing the configured text. → Task 3.
3. **Section break (DOCX)** — `AddSection()` re-opened yields ≥ 2 `SectionProperties` and the
   intermediate one is `nextPage`. → Task 3.
4. **Alignment (DOCX)** — `AlignRight()`/`AlignCenter()` produce `w:jc w:val="right"`/`"center"`
   in the footer/header part. → Task 3.
5. **PDF smoke with header/footer/fields** — export with a footer `Page X / Y` plus one
   `AddSection()` yields a non-empty `%PDF` with page count ≥ 2. → Task 4.
6. **Backward compatibility** — a v1-style doc with no header/footer/section still serializes to
   valid `.docx` (no header/footer parts) and `.pdf` unchanged. → Task 3 (DOCX) + existing v1 tests.
7. **Edge inputs** — null text in a header/footer span → empty run (no crash); a footer of a
   lone `PageNumber()` → a valid field. → Task 3.

---

### Task 1: Commit the existing implementation as a green baseline

The working tree is entirely untracked — the v1 model + serializers *and* the v2 additions were
never committed (only the design/plan initial commit exists). v1 and v2 live in the same files
(`WordDocument.cs`, both serializers), so they cannot be split at commit granularity. Commit
the current green state first; the test tasks add on top, each with its own commit, so no
commit references uncommitted code.

**Files (all existing, untracked — commit, do not create):**
- `FluentDocx/` (Model + Serialization, all TFMs green)
- `FluentDocx.Tests/`, `FluentDocx.Samples/`, `FluentDocx.slnx`, `README.md`
- `docs/superpowers/specs/2026-11-22-fluentdocx-v2-headers-footers-design.md`
- `docs/superpowers/specs/2026-11-23-fluentdocx-v3-reports-design.md`
- `.gitignore` (modified: adds `*.docx`/`*.pdf` sample-output ignore — keep it)

**Interfaces:**
- Consumes: the full v1+v2 implementation.
- Produces: a committed green baseline so later commits add only tests/sample/docs.

- [ ] **Step 1: Confirm the baseline is green and the dependency rule holds**

Run:
```bash
dotnet build
dotnet test
dotnet list package -r net8.0 --project FluentDocx
```
Expected: build succeeds on net8/9/10; `36/36` tests pass; the dep listing shows only
`DocumentFormat.OpenXml` and `QuestPDF`.

- [ ] **Step 2: Commit the baseline**

```bash
git add -A
git commit -m "feat: v1 model/serializers + v2 sections, headers/footers, PAGE/NUMPAGES fields

Co-Authored-By: Claude Code <noreply@anthropic.com>"
```

---

### Task 2: Model-level v2 tests (public surface only)

**Files:**
- Modify: `FluentDocx.Tests/Model/WordDocumentTests.cs` (append the new tests to the class)

**Interfaces:**
- Consumes (public surface — the only surface tests may touch, since there is no
  `InternalsVisibleTo`):
  - `WordDocument.AddSection() : WordDocument`
  - `WordDocument.Header(Action<WordPageContentBuilder>) : WordDocument`
  - `WordDocument.Footer(Action<WordPageContentBuilder>) : WordDocument`
  - `WordSection : WordElement` (public)
  - `WordDocument.Elements : IReadOnlyList<WordElement>`
- Produces: nothing for later tasks; pure coverage.

Header/footer *content* is internal, so last-call-wins and alignment are NOT asserted here —
they are pinned via round-trip in Task 3. This task covers only what the public surface shows:
`AddSection` ordering and null-configure rejection.

- [ ] **Step 1: Write the tests** in `WordDocumentTests.cs`:

```csharp
[Fact]
public void AddSection_AppendsSectionElement_KeepingOrder()
{
    var doc = WordDocument.Create()
        .AddParagraph("a")
        .AddSection()
        .AddParagraph("b");

    Assert.Collection(
        doc.Elements,
        e => Assert.IsType<WordParagraph>(e),
        e => Assert.IsType<WordSection>(e),
        e => Assert.IsType<WordParagraph>(e));
}

[Fact]
public void AddSection_ReturnsThis_IsChainable()
{
    var doc = WordDocument.Create();
    Assert.Same(doc, doc.AddSection());
}

[Fact]
public void Header_NullConfigure_Throws()
    => Assert.Throws<ArgumentNullException>(
        () => WordDocument.Create().Header(null!));

[Fact]
public void Footer_NullConfigure_Throws()
    => Assert.Throws<ArgumentNullException>(
        () => WordDocument.Create().Footer(null!));
```

- [ ] **Step 2: Run them**

Run: `dotnet test --filter "FullyQualifiedName~WordDocumentTests"`
Expected: PASS. (Implementation exists; a failure means the model is wrong — fix `WordDocument`.)

- [ ] **Step 3: Commit**

```bash
git add FluentDocx.Tests/Model/WordDocumentTests.cs
git commit -m "test: v2 model — AddSection ordering and null-configure rejection

Co-Authored-By: Claude Code <noreply@anthropic.com>"
```

---

### Task 3: DOCX round-trip v2 tests

**Files:**
- Modify: `FluentDocx.Tests/Serialization/OpenXmlDocxSerializerTests.cs`
  (append tests; reuse the existing `Render` helper and the `WordprocessingDocument.Open`
  pattern already in the file)

**Interfaces:**
- Consumes: `OpenXmlDocxSerializer.Serialize`, the v2 fluent API
  (`Header`/`Footer`/`AddSection`, `WordPageContentBuilder.Align*`/`Text`/`PageNumber`/
  `TotalPages`).
- Produces: nothing for later tasks; pure coverage.

Re-open the produced bytes with `WordprocessingDocument.Open(ms, false)` and assert on the
re-opened package. Exact shapes the serializer already emits (Open XML SDK `3.5.1`):
header/footer parts via `AddNewPart<HeaderPart/FooterPart>()`; text → `Run > Text`; alignment
center/right → `ParagraphProperties.Justification.Val = "center"/"right"` (left emits **no**
`w:jc`); a field → `FieldChar(Begin) / FieldCode(" PAGE "/" NUMPAGES ") / FieldChar(Separate) /
Text("1") / FieldChar(End)`; `AddSection` → an empty paragraph whose `ParagraphProperties`
carries a `SectionProperties` with `SectionType.Val = "nextPage"`; every `SectionProperties`
(intermediate + final) carries `HeaderReference`/`FooterReference` when parts exist; no
header/footer → no parts and no references.

- [ ] **Step 1: Write the tests** (one per Review-Focus item it owns):

```csharp
[Fact]
public void RoundTrip_HeaderFooter_PartsPresent_WithConfiguredText()
{
    var bytes = Render(
        WordDocument.Create()
            .AddParagraph("Corps")
            .Header(h => h.Text("Confidentiel"))
            .Footer(f => f.Text("Rapport 2026")));

    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var main = d.MainDocumentPart!;

    var header = Assert.Single(main.HeaderParts);
    Assert.Contains("Confidentiel", header.Header.InnerText);
    var footer = Assert.Single(main.FooterParts);
    Assert.Contains("Rapport 2026", footer.Footer.InnerText);
}

[Fact]
public void RoundTrip_FooterFields_EmitPageAndNumPagesInstructions()
{
    var bytes = Render(
        WordDocument.Create()
            .AddParagraph("Corps")
            .Footer(f => f.Text("Page ").PageNumber().Text(" / ").TotalPages()));

    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var footer = Assert.Single(d.MainDocumentPart!.FooterParts).Footer;
    var instructions = footer.Descendants<DocumentFormat.OpenXml.Wordprocessing.FieldCode>()
        .Select(f => f.Text)
        .ToList();

    Assert.Contains(" PAGE ", instructions);
    Assert.Contains(" NUMPAGES ", instructions);
    // Canonical complex field: begin + separate + end per field.
    var begins = footer.Descendants<DocumentFormat.OpenXml.Wordprocessing.FieldChar>()
        .Count(f => f.FieldCharType == FieldCharValues.Begin);
    Assert.Equal(2, begins);
}

[Fact]
public void RoundTrip_AddSection_ProducesNextPageSectionBreak()
{
    var bytes = Render(
        WordDocument.Create()
            .AddParagraph("Première")
            .AddSection()
            .AddParagraph("Deuxième"));

    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var sectPrs = d.MainDocumentPart!.Document!.Body!.Descendants<SectionProperties>().ToList();

    Assert.Equal(2, sectPrs.Count);
    var nextPages = sectPrs
        .Select(s => s.SectionType)
        .Where(t => t is not null && t.Val == SectionMarkValues.NextPage)
        .Count();
    Assert.Equal(1, nextPages);
}

[Fact]
public void RoundTrip_Alignment_EmittedAsJustification()
{
    var bytes = Render(
        WordDocument.Create()
            .AddParagraph("Corps")
            .Header(h => h.AlignCenter().Text("Centre"))
            .Footer(f => f.AlignRight().Text("Droite")));

    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var main = d.MainDocumentPart!;

    var headerJc = main.HeaderParts.Single().Header.Paragraphs.First()
        .ParagraphProperties?.Justification?.Val;
    Assert.Equal("center", headerJc);

    var footerJc = main.FooterParts.Single().Footer.Paragraphs.First()
        .ParagraphProperties?.Justification?.Val;
    Assert.Equal("right", footerJc);
}

[Fact]
public void RoundTrip_LastHeaderFooterCallWins()
{
    var bytes = Render(
        WordDocument.Create()
            .AddParagraph("Corps")
            .Footer(f => f.Text("premier"))
            .Footer(f => f.Text("second")));

    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var footers = d.MainDocumentPart!.FooterParts;
    Assert.Single(footers);
    Assert.Contains("second", footers.Single().Footer.InnerText);
    Assert.DoesNotContain("premier", footers.Single().Footer.InnerText);
}

[Fact]
public void RoundTrip_NoHeaderFooter_NoParts()
{
    var bytes = Render(WordDocument.Create().AddParagraph("Corps"));

    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var main = d.MainDocumentPart!;
    Assert.Empty(main.HeaderParts);
    Assert.Empty(main.FooterParts);
}

[Fact]
public void RoundTrip_NullTextSpan_EmptyRun_NoCrash()
{
    var bytes = Render(
        WordDocument.Create()
            .Header(h => h.Text(null!))
            .Footer(f => f.Text(null!)));

    Assert.NotEmpty(bytes);
    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var main = d.MainDocumentPart!;
    Assert.Single(main.HeaderParts);
    Assert.Single(main.FooterParts);
}

[Fact]
public void RoundTrip_LonePageNumberField_IsValid()
{
    var bytes = Render(WordDocument.Create().Footer(f => f.PageNumber()));

    using var d = WordprocessingDocument.Open(new MemoryStream(bytes), false);
    var footer = Assert.Single(d.MainDocumentPart!.FooterParts).Footer;
    var instructions = footer.Descendants<DocumentFormat.OpenXml.Wordprocessing.FieldCode>()
        .Select(f => f.Text)
        .ToList();
    Assert.Single(instructions);
    Assert.Equal(" PAGE ", instructions.Single());
}
```

Add the needed usings at the top of the file:
`using DocumentFormat.OpenXml;` and `using DocumentFormat.OpenXml.Wordprocessing;`
(`FieldChar`, `FieldCode`, `FieldCharValues`, `SectionMarkValues`, `SectionProperties`).

- [ ] **Step 2: Run them**

Run: `dotnet test --filter "FullyQualifiedName~OpenXmlDocxSerializerTests"`
Expected: PASS. If any fails, the serializer diverges from the shapes above — fix
`OpenXmlDocxSerializer`, do not loosen the assertion.

- [ ] **Step 3: Commit**

```bash
git add FluentDocx.Tests/Serialization/OpenXmlDocxSerializerTests.cs
git commit -m "test: v2 DOCX round-trip — header/footer parts, fields, section break, alignment

Co-Authored-By: Claude Code <noreply@anthropic.com>"
```

---

### Task 4: PDF v2 tests (header/footer + section forces a page)

**Files:**
- Modify: `FluentDocx.Tests/Serialization/QuestPdfExporterTests.cs` (append tests; reuse the
  `Export` helper)
- Modify: `FluentDocx.Tests/FluentDocx.Tests.csproj` (add one **test-only** package — see note)

**Interfaces:**
- Consumes: `QuestPdfExporter.Export`, the v2 fluent API.
- Produces: nothing for later tasks; pure coverage.

**Page-count dependency (the one decision this plan makes — flagged for the user):**
To assert "page count ≥ 2" robustly we read the produced PDF's page count. Counting
`/Type /Page` in the raw bytes is unreliable — QuestPDF emits compressed object streams — and
reaching QuestPDF's own `IPdfDocument.GetDocumentLength()` would require an internal hook in the
production exporter. The clean choice is a **test-only** reader, `UglyToad.PdfPig` (MIT, a
mature pure-.NET PDF parser). It is added to `FluentDocx.Tests` only, not the `FluentDocx`
library, so the dependency guard (`dotnet list package -r net8.0 --project FluentDocx` must show
only OpenXml + QuestPDF) still passes — the test project already carries xunit/coverlet.
**This is a judgment call against the "allowed deps only" rule; confirm with the user before
implementing.** The alternative is to keep the existing `%PDF`-header smoke check only and
assert the section break on the DOCX side (Task 3) instead of the PDF page count.

- [ ] **Step 1: Add the test-only dependency** (only if the user confirms)

Run:
```bash
dotnet add FluentDocx.Tests package UglyToad.PdfPig
```
Expected: package added to `FluentDocx.Tests.csproj` only. Re-run the guard to confirm the
library is untouched:
```bash
dotnet list package -r net8.0 --project FluentDocx
```
Expected: still only `DocumentFormat.OpenXml` + `QuestPDF`.

- [ ] **Step 2: Write the tests** in `QuestPdfExporterTests.cs` (add `using UglyToad.PdfPig;`
  and a page-count helper that reads bytes back through a fresh `MemoryStream`):

```csharp
private static int PageCount(byte[] bytes)
{
    using var doc = PdfDocument.Open(
        DocumentSource.FromStream(new MemoryStream(bytes)));
    return doc.PageCount;
}

[Fact]
public void Export_HeaderFooterFields_ProducesValidPdf()
{
    var bytes = Export(
        WordDocument.Create()
            .AddHeading("Rapport", 1)
            .AddParagraph("Corps")
            .Header(h => h.Text("Confidentiel"))
            .Footer(f => f.Text("Page ").PageNumber().Text(" / ").TotalPages()));

    AssertPdfHeader(bytes);
    Assert.True(PageCount(bytes) >= 1);
}

[Fact]
public void Export_Section_ForcesSecondPage()
{
    var bytes = Export(
        WordDocument.Create()
            .AddParagraph("Première")
            .AddSection()
            .AddParagraph("Deuxième"));

    AssertPdfHeader(bytes);
    Assert.True(PageCount(bytes) >= 2,
        "AddSection() must start a new page; expected at least 2 pages.");
}
```

- [ ] **Step 3: Run them**

Run: `dotnet test --filter "FullyQualifiedName~QuestPdfExporterTests"`
Expected: PASS. A `PageCount` of 1 on the section test means `PageBreak()` did not fire — fix
`QuestPdfExporter`.

- [ ] **Step 4: Commit**

```bash
git add FluentDocx.Tests/Serialization/QuestPdfExporterTests.cs FluentDocx.Tests/FluentDocx.Tests.csproj
git commit -m "test: v2 PDF — header/footer valid + section forces a page (PdfPig test-only)

Co-Authored-By: Claude Code <noreply@anthropic.com>"
```

---

### Task 5: Sample + README, then full verification

**Files:**
- Modify: `FluentDocx.Samples/Program.cs`
- Modify: `README.md`

**Interfaces:**
- Consumes: the full v2 public API.
- Produces: an updated runnable sample and README documenting the v2 slice and its deferred limits.

- [ ] **Step 1: Update `FluentDocx.Samples/Program.cs`** to demonstrate the v2 surface, mirroring
  the spec's usage. Keep the v1 content, then add a header, a `Page X / Y` footer, an
  `AddSection()` + a second section, and save both `.docx` and `.pdf`. Example shape:

```csharp
using var document = WordDocument.Create("rapport.docx");

document
    .AddHeading("Rapport annuel", 1)
    .AddParagraph("Voici le rapport de l'année 2026.")
    .Header(h => h.AlignLeft().Text("Confidentiel"))
    .Footer(f => f.AlignRight().Text("Page ").PageNumber().Text(" / ").TotalPages())
    .AddHeading("Statistiques", 2)
    .AddTable(table =>
    {
        table.AddRow("Année", "Chiffre d'affaires");
        table.AddRow("2025", "150 000 €");
        table.AddRow("2026", "200 000 €");
    })
    .AddSection()
    .AddParagraph("Deuxième section.");

document.Save();            // -> rapport.docx (header/footer/sections + PAGE/NUMPAGES fields)
document.SaveAs("rapport.pdf");
```

(`rapport.docx`/`rapport.pdf` are already ignored by `.gitignore`'s `*.docx`/`*.pdf` rules, so
running the sample creates no tracked artifacts.)

- [ ] **Step 2: Update `README.md`** — move the completed items out of "Coming in v2":
  - From "Coming in v2", remove "Sections, headers / footers" and "`PAGE` / `NUMPAGES` fields".
  - In "Status", note the v2 slice 1: document-global header/footer, `PAGE`/`NUMPAGES` fields,
    and `AddSection()` (new section on a new page), with a short usage snippet like the spec's.
  - Add a "Known limitations (v2 slice 1)" note: header/footer is document-global (no per-section
    distinct header/footer or geometry); one alignment per header/footer (no split left/right on
    the same line); header/footer content is plain text + fields (no bold/italic/size inside
    them); only `PAGE`/`NUMPAGES` fields are implemented.

- [ ] **Step 3: Run the sample and full verification**

Run:
```bash
dotnet run --project FluentDocx.Samples
dotnet build
dotnet test
dotnet list package -r net8.0 --project FluentDocx
```
Expected: sample prints its OK line and writes `rapport.docx`/`rapport.pdf` in the sample
directory; build green on net8/9/10; **all** tests pass (v1 + new v2); dep listing shows only
OpenXml + QuestPDF.

- [ ] **Step 4: Commit**

```bash
git add FluentDocx.Samples/Program.cs README.md
git commit -m "docs: sample + README for v2 header/footer/section/field slice

Co-Authored-By: Claude Code <noreply@anthropic.com>"
```

---

## Self-review (run by the plan author)

- **Spec coverage:** every v2 spec goal (document-global header/footer, `PAGE`/`NUMPAGES` in
  both serializers, `AddSection()`, dual serialization, no new library dep, v1 API unchanged)
  has a test or an explicit verification step; the spec's seven review-focus items each map to a
  test in Task 3 or Task 4. Gap: none.
- **Step scan:** each step is one action with a checkable result; the only multi-line bodies are
  the test code (fixed by the serializer's exact output) and the sample/README snippets (fixed by
  the spec's usage). No "handle edge cases" / "TBD" lines.
- **Type consistency:** test APIs use the exact names the serializers emit
  (`FieldCode.Text`, `FieldCharValues.Begin`, `SectionMarkValues.NextPage`,
  `Justification.Val`, `HeaderParts`/`FooterParts`, `PageCount`). `WordPageContentBuilder`
  public methods match (`Align*`/`Text`/`PageNumber`/`TotalPages`).
- **Review Focus:** all seven items exercised (see mapping above).
- **Proportion:** the implementation already exists, so the plan is test-and-doc centric and does
  not re-transcribe the serializers; code blocks are the tests themselves, which is what the
  executor cannot derive.
