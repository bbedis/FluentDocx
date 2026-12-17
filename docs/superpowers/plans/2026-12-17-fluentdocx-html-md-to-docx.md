# HTML and Markdown → DOCX — a plan

**Date:** 2026-12-17. **Status:** complete and merged on main (PR #10) — slices 1–6 built plus the
twelve losses two reviews of the PRs found, all twelve closed or answered; 183 import tests,
1439 + 55 green, 97.47% line
coverage. **Branch:** `feature/html-md-to-docx`, deleted after the merge.

---

## 1. The question

The library converts **out** and never **in**. `FluentDocx/Operations/HtmlConverter.cs` and
`MarkdownConverter.cs` are both `internal`, both `model → text`, and nothing in the repo parses
either format back. A caller holding a `.html` or `.md` file has no route into the model:
`WordDocument.Load("report.html")` opens the bytes and hands them to `OpenXmlDocxLoader`
(`WordDocument.cs:221-227` — `File.OpenRead`, no extension check, no guard), which is not an HTML
reader. The failure is not a clean one — it is whatever the SDK does with non-OPC bytes.

This plan adds the inbound path, for both formats, from a **file**, a **stream** and **text in
hand**.

## 2. Decisions — taken 2026-12-17

| Question | Decision |
|---|---|
| Parser | **Two packages added**, each amending NFR-2's table in the same commit as its code: `Markdig` (MIT, 1.6.0) for Markdown, `AngleSharp` (MIT, 1.11.1) for HTML. Both are pure .NET with zero transitive dependencies. Versions are what nuget.org's flat container reports as the newest stable as of today — pin whatever `dotnet restore` actually resolves and record it. |
| Entry points | Explicit `LoadHtml` / `LoadMarkdown` (path, stream) and `FromHtml` / `FromMarkdown` (text), **plus** `Load(path)` routing by extension. |
| HTML scope | **Everything parseable.** AngleSharp is a spec-compliant HTML5 parser: malformed markup recovers without throwing. The mapping covers what the model can state; the rest is dropped and each dropped kind is recorded once in `LoadIssues`. |
| Images | `data:` URIs **and** relative paths, resolved against the input file's folder. |

Three consequences worth stating plainly.

**No seam.** `IPdfImporter`, `IDocxLoader` and `IDocxRedactor` are public contracts with internal
implementations because a caller can plausibly swap the engine underneath them. Nobody swaps an
HTML tokenizer. Both importers are `internal`, no parser type reaches a public signature, so
NFR-3 holds without an `EngineOptions` slot — and so the new methods take **no `EngineOptions`
parameter**, because a parameter that configures nothing is worse than no parameter. If a caller
ever needs a substitutable importer, the slot goes where `PdfImporter` goes.

**The name split.** `Load*` takes a path or a stream; `From*` takes text. `LoadHtml(string)` cannot
mean both — a path and a markup string are both `string`, and telling them apart by sniffing
content is the silent fallback FR-01 criterion 1 rules out. Six methods, two names, no ambiguity.

**Routing is an addition, not a change of behaviour.** `Load` on a `.docx` path is untouched. On
`.html`/`.htm`/`.md`/`.markdown` it now imports instead of failing oddly. `Load(Stream)` stays
docx-only: a stream has no extension to route on, and guessing from its first bytes is the same
sniffing rejected above.

## 3. Public API

```csharp
// A file, or bytes from a stream.
public static WordDocument LoadHtml(string path)
public static WordDocument LoadHtml(Stream source)
public static WordDocument LoadMarkdown(string path)
public static WordDocument LoadMarkdown(Stream source)

// Markup in hand.
public static WordDocument FromHtml(string html)
public static WordDocument FromMarkdown(string markdown)

// Routing. Load and LoadAsync read the extension:
//   .docx           -> IDocxLoader                      (unchanged)
//   .html, .htm     -> HTML importer
//   .md, .markdown  -> Markdown importer
//   anything else   -> throws, as today
```

`FromHtml` / `FromMarkdown` are the same code as the path overloads minus `File.ReadAllBytes`; the
stream overloads read to text with a detectable encoding (AngleSharp and Markdig both accept a
`Stream` / `ReadOnlyMemory<byte>` with encoding detection, so the read is one line each and stays
in the library rather than in `File.ReadAllBytes` + `Encoding.UTF8.GetString`).

Async is deliberately absent: parsing markup is CPU work with no I/O to await, and `LoadAsync(path)`
already covers the file case for callers who are async throughout.

## 4. Where the code goes

| File | Job |
|---|---|
| `Operations/HtmlImporter.cs` *(internal)* | AngleSharp DOM → model |
| `Operations/MarkdownImporter.cs` *(internal)* | Markdig AST → model |
| `Operations/ImportMapping.cs` *(internal)* | the shared half: `style` attribute parse, colour parse, px → pt, scheme guard, base-directory resolution, applying a run's formatting state |
| `Operations/DocumentInput.cs` *(internal)* | extension → importer routing; beside the importers, symmetric with `Serialization/DocumentOutput.cs`, which routes saves |

Both importers build the model the way `OpenXmlDocxLoader` already does — `WordDocument`'s fluent
surface for the elements it can state (`AddHeading`, `AddParagraph(r => …)`, `AddBullet`,
`AddNumber`, `AddTable`, `AddImage`, `AddElements`), direct element construction for the rest, and
`Model.LoadIssues.Add(…)` for what it dropped (`OpenXmlDocxLoader.cs:31-60` is the idiom, including
the per-element `try/catch` that makes a load best-effort rather than all-or-nothing).

No new model surface. Everything the importers need already exists: run formatting
(`Bold`/`Italic`/`Underline`/`Strike`/`FontName`/`FontSize`/`Color`/`Highlight`/`VerticalText`),
`WordParagraph.HeadingLevel` and `Alignment`, `WordListItem.IndentLevel`, `WordCell.ColSpan`/
`RowSpan`/`ShadeColor`, `WordRule`, `WordHyperlink`, and a `'\n'` in run text — the serializer
already writes that as a `w:br` (`OpenXmlDocxSerializer.cs:1035`), so a `<br>` costs one character
and not a new element.

## 5. The mapping

### 5.1 HTML → model

Block level, walked from `document.Body` in document order:

| HTML | Model |
|---|---|
| `h1`–`h9` | `AddHeading(text, level)` — clamped 1–9 |
| `p` | `AddParagraph(...)` |
| `div`, `section`, `article`, `main`, `body`, `blockquote`, `center`, unknown block containers | flow containers — their children are walked as block flow; text that no block claims becomes one paragraph |
| `blockquote` | paragraphs; the indent it implies is **not** stated — CSS's 40 px is a browser's number, not a document's, and §5.1's own rule is that a value which is not evidenced is ignored rather than guessed |
| `hr` | `AddRule()` at `WordRule.DefaultWeightPt` |
| `ul` / `ol` / `li` | `AddBullet` / `AddNumber`; nesting depth → `IndentLevel`; `ol` → numbered |
| `pre`, `code` (block) | a paragraph whose runs are monospace and whose whitespace is preserved verbatim |
| `table` | `AddTable(t => …)` — `tr` → row, `td`/`th` → cell, `th` → bold text, `colspan`/`rowspan` → `ColSpan`/`RowSpan`, a `thead` → `RepeatHeader()`, a nested table → a nested cell |
| `img` | `AddImage(bytes, format, width, height)` — see §6 |
| `a[href]` | run-level `r.Hyperlink(url)` when it wraps part of a paragraph; `AddHyperlink(text, url)` when it is the paragraph's whole content |
| `br` | `'\n'` in the current run |
| `title` | `Properties.Title` |
| `meta[name=author]` / `[keywords]` / `[description]` | `Properties.Author` / `.Keywords` / `.Comments` |
| `style="page-break-before:always"` on any block | `AddSection()` — this is how our own `ToHtml` states a section, so the fixed point in §7.6 closes |

Inline level, carried as formatting state over the text nodes it wraps: `b`, `strong` → bold;
`i`, `em` → italic; `u`, `ins` → underline; `s`, `del`, `strike` → strike; `code`, `kbd`, `samp`,
`tt` → monospace; `sup`, `sub` → `VerticalText`; `mark` → highlight; `font[color]`, `span[style]` →
colour; `w:br`-equivalents as above. Nesting composes — a `<strong><em>` is both.

`small` is **not** mapped, against this table's first draft: a relative size has no absolute
meaning without the base it scales from, and the document states no base. Its words are kept and
its size is not stated, which is the same answer a `<span class>` gets.

The `style` attribute is read for six properties and nothing else: `text-align`, `font-weight`,
`font-style`, `text-decoration`, `color`, `background-color`. Parsing is split-on-`;` then
split-on-`:`, trimmed and lowercased; a value that does not parse is ignored, not guessed. A class
or id never maps to anything — the model has no selector surface.

Dropped, each recorded once in `LoadIssues` under its kind: `script`, `style`, `head`, `meta` other
than the three above, `link`, `nav`, `form`, `input`, `button`, `select`, `svg`, `math`, `iframe`,
`canvas`, `video`, `audio`, comments, and any CSS layout (`float`, `flex`, `grid`, `position`) —
these are a browser's job, not a document's.

### 5.2 Markdown → model

Markdig's AST, mapped to the same target so both formats produce the same model from the same
document:

| Markdown | Markdig node | Model |
|---|---|---|
| `# …` – `###### …` | `HeadingBlock.Level` | `AddHeading(text, level)` |
| paragraph | `ParagraphBlock` | `AddParagraph(...)` |
| `-`/`*`/`+`, `1.` | `ListBlock` → `ListItemBlock` | `AddBullet` / `AddNumber`, nesting → `IndentLevel` |
| `>` | `QuoteBlock` | paragraph, indent recorded as dropped |
| ` ```lang `, indented code | `CodeBlock` — a `FencedCodeBlock` is one with a fence around it; the text is `LeafBlock.Lines`, not `CodeBlockLines` | monospace paragraph, whitespace preserved |
| `---`, `***` | `ThematicBreakBlock` | `AddRule()` |
| `\| pipe tables \|` | `Table` → `TableRow` → `TableCell` — there is no row group | `AddTable(...)` |
| `[text](url)` | `LinkInline` (`Url`, `Title`, `IsImage`) | hyperlink — body-level when it is the paragraph's whole content |
| `![alt](src)` | `LinkInline` with `IsImage` | `AddImage(...)` — see §6 |
| `*em*`, `**strong**`, `***both***` | `EmphasisInline` — `DelimiterCount` 1/2/3+ | italic / bold / both |
| `~~strike~~` | `EmphasisInline` with `DelimiterChar '~'` | strike |
| `` `code` `` | `CodeInline` | monospace run |
| hard break, soft break | `LineBreakInline` | `'\n'`, a space |
| `<url>` | `AutolinkInline` | hyperlink |
| `&amp;` | `HtmlEntityInline` | the character it names |
| raw HTML block / inline | `HtmlBlock`, `HtmlInline` | skipped and recorded in slice 5; feeding it back through `HtmlImporter` is a decision, not a default |

One pipeline, built once and reused: `new MarkdownPipelineBuilder().UseAdvancedExtensions().Build()`
— tables, strikethrough, task lists and footnotes in one call, which is the whole reason Markdig is
a dependency here rather than a hand-rolled scanner. `UseAdvancedExtensions` also enables HTML
parsing; the plan does not disable it, because §5.2's last row says what happens to the nodes it
produces.

Facts above are Markdig 1.x's: block node names carry the `Block` suffix (`ParagraphBlock`,
`HeadingBlock`, `ListBlock`, `ListItemBlock`, `QuoteBlock`, `ThematicBreakBlock`, `FencedCodeBlock`,
`CodeBlock`, `HtmlBlock`) and inlines are `LiteralInline`, `CodeInline`, `LineBreakInline`,
`EmphasisInline`, `LinkInline`, `AutolinkInline`, `HtmlInline`, `HtmlEntityInline`, inlines forming
a doubly-linked sibling list. AngleSharp's side is `AngleSharp.Html.Parser.HtmlParser` with
`ParseDocument(string)`, `ParseDocument(ReadOnlyMemory<byte>, Encoding?)` and
`ParseDocumentAsync(string, CancellationToken)` overloads, an `IHtmlDocument.Body` to walk,
`QuerySelector`/`QuerySelectorAll` for the named lookups, and **no exceptions on malformed input** —
its diagnostics arrive through an interface whose exact name is to be confirmed at the first
compile, which is the one API fact in this plan not yet pinned.

## 6. The trust boundary — images and schemes

Importing a file is accepting untrusted input, so the two paths that reach outside the markup are
closed off explicitly.

- **Embedded image.** `src`/destination of the form `data:<mime>;base64,<payload>` decodes to bytes;
  the format is inferred from the bytes by `WordImage.InferFormat`, and the declared mime is a hint
  only. An undecodable or empty payload is skipped and recorded.
- **File image.** A scheme-less relative `src`, resolved against **the input file's folder** — for
  a path input, `Path.GetDirectoryName(path)`; for a stream or text input there is no folder, so a
  relative `src` is skipped and recorded rather than resolved against the process's working
  directory. Absolute paths, `file:` URLs, and any path that normalises outside the base folder are
  refused and recorded: an imported document must not read the caller's disk by walking `..`.
- **No network, ever.** `http:`, `https:` and every other scheme on an image is skipped and
  recorded. An import performs no fetch.
- **Link schemes.** `javascript:`, `vbscript:` and `data:` hrefs become their text with no anchor —
  the same allowlist `HtmlConverter.IsSafeScheme` applies on the way out, reached through the shared
  `ImportMapping` guard so the two directions cannot drift.

## 7. Slices

Each slice lands green with coverage held at ≥ 95% (NFR-5), its own tests, and the spec amended in
the same commit (§8).

**Slice 1 — the route and the plain document.** Two `PackageReference`s; `ImportMapping` with the
scheme guard and px → pt; `HtmlImporter` for headings, paragraphs, `br`, `hr` and the flow
containers; `DocumentInput` routing; `LoadHtml`, `FromHtml`, and `Load`/`LoadAsync` by extension.
*Tests:* `HtmlToDocxTests` (headings 1–6, paragraphs, `br` → `w:br`, `hr` → rule, `div` soup,
malformed markup recovers), `ImportRoutingTests` (each extension routes; an unknown extension still
throws; `Load(Stream)` still docx-only). — **Built.** Two amendments found on the way: routing went
into `WordDocument` beside the two `Load` overloads rather than into a `DocumentInput` file (one
call site each, no third caller to justify the file), and only `AngleSharp` was referenced — Markdig
arrives with slice 5, so a package is never in the table ahead of its code.

**Slice 2 — formatting and links.** The inline tags of §5.1, the six `style` properties, run-level
hyperlinks, body-level `AddHyperlink`, and the dropped-kinds recording. *Tests:* bold/italic/
underline/strike/monospace/sup-sub/colour/highlight each survive a save → load; a nested
`<strong><em>` is both; `javascript:` hrefs lose the anchor and keep the text; a dropped `script`
records one issue. — **Built**, with three amendments:

- **The two hyperlink routes are told apart by position, not by content.** §5.1 said run-level
  "when it wraps part of a paragraph" and body-level "when it is the paragraph's whole content";
  the second half is wrong, because `HtmlConverter` writes a `WordHyperlink` as an anchor with **no
  paragraph around it**. So: an `<a>` standing in the flow becomes `AddHyperlink`, an `<a>` inside a
  block's inline content becomes `WordRun.HyperlinkUrl`. `<p><a href>text</a></p>` keeps both its
  paragraph and its link, which the content rule would have thrown away.
- **Runs are never merged.** One run per span out is one span per run back. Merging adjacent text
  into a previous run — what slice 1 did — is invisible in `FullText` and fatal to the fixed point:
  two spans of the same colour come back as one and re-export as one.
- **A block's own `style` reaches the runs it holds.** `<p style="font-weight:bold">` bolds its
  words, as CSS has it; slice 1 read a block's style for `text-align` only.

**Slice 3 — structure.** Lists with nesting levels, tables with spans/`thead`/nested cells,
blockquotes, `pre`/`code`. *Tests:* a nested `ul` gives `IndentLevel` 0/1; `ol` is numbered;
`colspan`/`rowspan` land on the cell; a `thead` repeats; a nested table lands in its cell. —
**Built**, and the nested-table exception this slice first recorded **has since been closed**:
`HtmlConverter` writes a cell as `Escape(cell.Text)` and never as its elements, so *our own* output
carries no nested table — but a third party's `.html` does, and the import was walking past one and
losing its words without a word of record. `WordCell.Elements` exists, the serializer writes it
(`WordTable t => ToTable(t)`), so a nested table now travels as the cell's own nested element, with
the cell's words becoming a paragraph beside it.

`shortcut:` the loader never filled `WordCell.Elements`, so a nested table comes back flattened into
the cell's text — the import writes it, the read does not reconstruct it. That is a loader gap and
not FR-25's; the importer's test states the write and not the round trip.

**Slice 4 — images and properties.** `data:` URIs, relative paths against the base folder, the
`..`/absolute/`file:` refusals, `title`/`meta` → properties. *Tests:* an embedded PNG round-trips
with its bytes and size; `width`/`height` in px become points; a relative `src` resolves; a
`../../secret` is refused and recorded; a stream import records the same refusal.

**Slice 5 — Markdown. Built.** `MarkdownImporter` over the one advanced pipeline, `LoadMarkdown`
and `FromMarkdown`, and routing already in place from slice 1. *Tests:* each row of §5.2 on a
handcrafted document; a nested list; a pipe table; `***both***`; a `~~strike~~`; a fenced code block
keeps its whitespace; an image by `data:` URI and by relative path.

Three amendments the first compile forced, each found by a probe that dumped the assembly rather
than by reading the plan:

- **`CodeBlock.CodeBlockLines` is a stub.** It is a `List<CodeBlockLine>` the parser never fills,
  and `CodeBlockLine`'s only public member is `TriviaBefore` — an empty list of objects carrying no
  content. The code's text is `LeafBlock.Lines`, a public `StringLineGroup` **field**, read as
  `code.Lines.ToSlice().ToString()`; one case answers a fenced block and an indented one because a
  `FencedCodeBlock` *is* a `CodeBlock`.
- **`ContainerBlock` has no `Children`.** It *is* the child list — `foreach` over it, `OfType<T>()`
  over it. A `ListItemBlock` and a `TableCell` are `ContainerBlock`s holding blocks, so neither
  states an `Inline`; the inline content is the first `LeafBlock` below, found depth-first in source
  order so an item's own text is reached before a nested list it holds.
- **`<https://example.com>` is an `AutolinkInline`**, a `LeafInline` beside `LinkInline`, not a
  `LinkInline` with `IsAutoLink` set — so it needs its own case, and its text is its target.

The tests caught one real defect on the way: a paragraph holding nothing but a picture stated no run
text, and the "states nothing, adds nothing" guard returned before the pictures were added, so
every `![alt](src)` on a line of its own was dropped without a word. The guard now decides the
paragraph and the pictures separately.

**Slice 6 — the fixed point and the docs. Built.** The acceptance measurement of §7.6, the Samples
demo, README, `docs/features.md`, `CLAUDE.md`'s state and dependency table, and the coverage
measurement. *Tests:* the fixed point is a fact in `HtmlToDocxTests`
(`ToHtml_ThenFromHtml_ThenToHtml_IsTheSameDocument`), not a class of its own — one test stating one
property beat a second file for it.

### 7.6 The measurement

The acceptance criterion is not "it parses" but **our own output comes back**:

1. `ToHtml()` → `FromHtml` → `ToHtml()` is **byte-identical** to the first output, for a document
   that states everything `ToHtml` can state. `ToHtml` emits `<h1>`–`<h6>`, `<p>`, `<hr />`,
   `<table>`/`<tr>`/`<td>` with `colspan`/`rowspan` and a `background-color` style, `<ul>`/`<ol>`/
   `<li>`, `<a href>`, `<img src="data:…">` with px `width`/`height`, `<div
   style="page-break-before:always">` for a section, and `<header>`/`<footer>` for chrome — every
   one of those has an inbound row in §5.1, so the claim is exact rather than approximate. An
   integer px width becomes `px × 0.75` pt and back to the same integer px, so image sizes are exact
   too.
2. `ToMarkdown()` → `FromMarkdown` → `ToMarkdown()` preserves the **element census** — Markdown
   drops alignment and colour by statement (FR-20), so string equality is not the claim there.
3. A real-world-shaped HTML file (a pandoc or Word export: nested `div`s, inline `style` soup,
   `&nbsp;`, entities, a `class`-laden table) imports with its text and tables intact and records
   what it dropped, rather than throwing.

Anything `ToHtml` itself drops — the watermark, comments, revisions, footnotes — is outside the
fixed point and stays so.

### 7.7 What measuring it on a real document found (2026-12-17)

The CV leg of `TmpCVRoundTrip` — `cv_html_from_docx.html`, 45 402 characters, imported, written as
`cv_docx_from_html.docx` and rasterised into `images/from_html` against `images/from_docx`:

**The fixed point closes.** `ToHtml()` → `FromHtml` → `ToHtml()` is byte-identical, all 45 402
characters, on a document that was not written for the test.

**The rendered layout does not close, and the cause is entirely outbound.** `ToHtml` states no
paragraph spacing, no page geometry, no table borders and no column widths, and it flattens a
nested list — `Visit(WordListItem)` opens a `<ul>` or an `<ol>` when the tag changes and never
nests one inside an `<li>`, so a level-1 bullet comes back at level 0. Measured: 12 pages against
the reference's 13, the tables' cells one word to a line where the reference has a full-width
bordered row, and every bullet at one level.

None of that is an import defect. Each of the four is a thing `HtmlConverter` never wrote, so
there was nothing to read. **The open question this leaves is whether the outbound half should
state them** — a slice 7, not part of this plan: it would change `ToHtml`'s output for every
existing caller, and §7.6's byte-identity claim is about what `ToHtml` *can* state, which it now
does completely.

## 8. Spec amendments, in the same commits

- **NFR-2** — two rows in the allowed-deps table: `Markdig` and `AngleSharp`, MIT, pinned at the
  restored version, each tied to this feature. Without this amendment the packages are not
  permitted, so the amendment is part of slice 1, not a follow-up.
- **FR-01** — a bullet for the routing, and a criterion: `Load` on an `.html`/`.md` path imports; an
  unrecognised extension still throws.
- **FR-25** — the requirement, its mapping and its acceptance criteria (written into `SPEC.md`
  now, marked *planned*, and un-marked as each slice lands).
- **§6** — one out-of-scope row: CSS-driven layout.
- **§7** — the recorded limitations below.
- **§8** — the verification-map row.

## 9. What is not in this plan

- **No change to `HtmlConverter`** — the outbound half states what it always stated. §7.7 names
  the four things it does not state and leaves extending it as a decision.
- **No seam** (§2) and no `EngineOptions` parameter on the new methods.
- **No async** over the new methods; `LoadAsync(path)` routes.
- **No CSS**, beyond the six inline properties of §5.1 — no classes, no stylesheets, no cascade.
- **No raw HTML inside Markdown** mapped to elements in slice 5; skipped and recorded. Mapping it
  through `HtmlImporter` is a one-line change if a caller asks.
- **No front matter** (YAML/TOML) → document properties.
- **No `blockquote` indent**, no list-style glyphs beyond the model's own, no `col`/`colgroup`
  width.

Risks, stated: Markdig's node names changed between 0.x and 1.x, so the first compile is where a
wrong name shows up rather than now; AngleSharp's diagnostics interface is the one unpinned API
fact; and a document whose formatting lives entirely in CSS classes imports as plain text — which
is correct, and the reason §5.1 records dropped kinds instead of failing.

**Retired by the build:** AngleSharp needed no diagnostics interface at all — `HtmlParser` throws
nothing on malformed input and the import is best-effort by construction, so there was nothing to
read. Markdig's node names were right and two of its *members* were not — see slice 5's amendments;
the risk was real, but it was not the one named.