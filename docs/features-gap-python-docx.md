# FluentDocx vs. python-docx — Feature Comparison

**Date:** 2026-12-07
**FluentDocx side:** measured against the working tree @ `49914c1` (post-D3), by enumerating the public API surface in `Model/` and `Serialization/` — not recalled.
**python-docx side:** measured against `python-openxml/python-docx` **master**, latest release **1.2.0** (PyPI, checked 2026-12-07). The API was read from the source files themselves, fetched the same day: `text/font.py`, `text/parfmt.py`, `text/run.py`, `text/paragraph.py`, `text/hyperlink.py`, `table.py`, `oxml/text/font.py`, `oxml/table.py`, `document.py`, `section.py`, `comments.py`.

> **Provenance.** Both columns are measured from source. Where this doc says python-docx "does not expose" something, it means the public class has no such property — the oxml layer may still declare the element (so a document carrying it survives a python-docx round-trip), but no public setter exists to write one. That distinction is the whole of §4.

---

## 1. Headline

The v7 plan's D3 phase (built 2026-12-07) closed the formatting gap that motivated it. This comparison re-measures the same surface **after** D3, and corrects two claims the plan made about python-docx (§4): python-docx does not actually expose **character spacing** or **cell margins** through its public API. On both, FluentDocx now leads.

The plan's conclusion stands and is now measurable: **content parity, not formatting parity.** python-docx is a formatting library with a thin content surface; FluentDocx is a content engine whose formatting surface D3 brought to parity on the properties python-docx genuinely exposes. The content asymmetry runs the other way (§3) and D3 did not touch it.

---

## 2. Formatting gap table (the D3 scope)

### 2.1 Run level

| python-docx (measured) | OOXML | FluentDocx (measured) | Verdict |
|---|---|---|---|
| `font.bold` (tri-state) | `w:b` | `WordRun.Bold` (bool?), `WordRunBuilder.Bold()`, `WordParagraph.Bold` | **Parity** — both distinguish "unset" from "off" at the run |
| `font.italic` | `w:i` | `WordRun.Italic`, `.Italic()`, `WordParagraph.Italic` | **Parity** |
| `font.underline` (`bool \| WD_UNDERLINE`) | `w:u` | `WordRun.Underline` (bool), `.Underline()`, `WordParagraph.Underline` | **Partial** — python-docx takes an underline *style* enum; FluentDocx is single-line bool only |
| `font.strike` | `w:strike` | `WordRun.Strike`, `.Strike()`, `WordParagraph.Strike` | **Parity** |
| `font.subscript` / `font.superscript` | `w:vertAlign` | `WordRun.VerticalText` (`WordVerticalTextAlignment`: Normal/Subscript/Superscript), `.Subscript()`/`.Superscript()`, `WordParagraph.VerticalText` | **Parity** |
| `font.highlight_color` (`WD_COLOR_INDEX \| None`) | `w:highlight` | `WordRun.Highlight` (`WordHighlight` — the 15 OOXML values), `.Highlight()`, `WordParagraph.Highlight` | **Parity** — python-docx clears with `None`, FluentDocx with `null` |
| — *(no public property)* | `w:spacing` in `rPr` | `WordRun.CharacterSpacing` (points), `.CharacterSpacing(pts)`, `WordParagraph.CharacterSpacing` | **FluentDocx leads** — see §4 |
| `font.name`, `font.size`, `font.color.rgb` | `w:rFonts`, `w:sz`, `w:color` | `FontName`, `FontSize`, `Color` | **Parity** |
| `font.all_caps`, `small_caps`, `double_strike`, `emboss`, `imprint`, `hidden`, `web_hidden`, `no_proof`, `outline`, `shadow`, `rtl`, `complex_script`, `math`, `spec_vanish`, `snap_to_grid` | various | absent | **Gap** — 15 decorations python-docx has, FluentDocx does not |

### 2.2 Paragraph level

| python-docx (measured) | OOXML | FluentDocx (measured) | Verdict |
|---|---|---|---|
| `paragraph_format.alignment` (`WD_ALIGN_PARAGRAPH`) | `w:jc` | `WordParagraph.Alignment` (`WordAlignment`: Left/Center/Right/Justify) | **Parity** |
| `space_before` / `space_after` | `w:spacing` before/after | `SpacingBefore` / `SpacingAfter` | **Parity** |
| `line_spacing` (float → multiple) | `w:spacing w:line` + `lineRule` | `LineSpacing` (multiple, `lineRule="auto"`) | **Parity** on the multiple rule |
| `line_spacing` (Length → exact) + `line_spacing_rule` (`WD_LINE_SPACING`: SINGLE/MULTIPLE/EXACTLY/AT_LEAST) | `lineRule` exact/atLeast | absent | **Gap — deliberate.** D3.2 decided not to add an exact-height rule without a consumer that needs one |
| `left_indent` | `w:ind w:left` | `LeftIndent` | **Parity** |
| `right_indent` | `w:ind w:right` | absent | **Gap** |
| `first_line_indent` (negative → hanging) | `w:ind w:firstLine` / `w:hanging` | `FirstLineIndent` / `HangingIndent` (mutually exclusive counterparts) | **Parity** — python-docx expresses hanging as a negative first-line indent; FluentDocx carries both properties |
| `tab_stops` (position, alignment, **leader**) | `w:tabs` / `w:tab` | `TabStops` (`WordTabStop`: position, alignment) | **Partial** — python-docx tab stops carry a leader (`WD_TAB_LEADER`: dots, dashes…); FluentDocx stops do not |
| `keep_with_next` | `w:keepNext` | `KeepWithNext` | **Parity** |
| `keep_together` | `w:keepLines` | `KeepLines` | **Parity** |
| `widow_control` | `w:widowControl` | `WidowControl` | **Parity** |
| `page_break_before` | `w:pageBreakBefore` | absent | **Gap** |
| `paragraph.style` | `w:pStyle` | `StyleName` + `HeadingLevel` | **Parity** |

### 2.3 Table level

| python-docx (measured) | OOXML | FluentDocx (measured) | Verdict |
|---|---|---|---|
| `row.height` + `row.height_rule` (`WD_ROW_HEIGHT_RULE`: AUTO/AT_LEAST/EXACTLY) | `w:trHeight` | `WordRow.RowHeight` (minimum only, `atLeast`) | **Partial** — python-docx carries all three rules; FluentDocx the minimum one (a D3.3 decision) |
| — *(no public property)* | `w:tblCellMar` | `WordTable.CellMargins` (`WordCellMargins`, per side, points) | **FluentDocx leads** — see §4 |
| `table.style` | `w:tblStyle` | `WordTable.StyleName` (+ table-type style inference, D3.3) | **Parity** |
| `cell.merge(other)` (horizontal + vertical) | `w:gridSpan` + `w:vMerge` | `WordCell.ColSpan` + `WordCell.RowSpan` | **Parity** — different mechanism: python-docx merges two existing cells; FluentDocx declares a span on one cell and the serializer pairs `w:vMerge` restart/continue across rows |
| `cell.width` | `w:tcW` | absent | **Gap** — per-cell width |
| `table.columns[i].width`, `add_column(width)` | `w:gridCol w:w` | `WordTable.ColumnWidths(params double[])` | **Parity** at table level; python-docx can add a column after the fact, FluentDocx sets widths up front |
| `table.alignment` | `w:jc` in `tblPr` | absent | **Gap** |
| `table.autofit` | `w:tblLayout` | absent | **Gap** |
| `cell.vertical_alignment` | `w:vAlign` | `WordCell.VerticalAlignment` | **Parity** |
| — *(no public property)* | `w:tblBorders` / `w:tcBorders` | `WordTable.Borders(...)` and `WordCell.Borders(...)` per side | **FluentDocx leads** — python-docx's oxml layer declares the border elements but the public `Table`/`Cell` API exposes no border setter |
| — *(no public property)* | `w:shd` (cell shading) | `WordCell.ShadeColor` | **FluentDocx leads** — same shape: declared in oxml, not exposed publicly |
| — *(no public property)* | `w:tblHeader` (repeat header) | `WordTable.RepeatHeader()` | **FluentDocx leads** — `w:tblHeader` is in python-docx's `CT_TrPr` tag sequence, but `_Row` exposes no repeat-header property |

---

## 3. Where FluentDocx leads — the content surface

python-docx has **none** of the following, measured from `document.py`, `table.py`, `text/run.py`, `text/paragraph.py`:

| Capability | FluentDocx |
|---|---|
| Fields (`PAGE`, `NUMPAGES`, …) | `WordField` + `WordFieldKind` |
| Bookmarks | `WordBookmark` |
| Footnotes / endnotes | `WordFootnote` / `WordEndnote` |
| Content controls (`w:sdt`) | `WordContentControl` |
| Table of contents | `WordTableOfContents` |
| Tracked changes | `WordRevision` + accept/reject |
| Merge / split / compare | `Merge`, `SplitBySection`, `CompareWith` |
| Redaction | `Redact(selector)` |
| Template engine (tokens, loops, conditionals) | `Replace`, `ApplyTemplate`, `InspectTemplate`, `Merge<T>` |
| PDF export | `SavePdf` |
| Hyperlink **creation** | `AddHyperlink(text, url)` — python-docx's `Hyperlink` is read-only (`address`, `fragment`, `runs`, `text`, `url`); there is no public API to add one |
| Native lists / numbering | `AddBullet` / `AddNumber` with a real numbering part — python-docx has no numbering API in the sources measured; lists are reachable only via built-in styles in its default template |
| Horizontal rule | `AddRule` |
| Watermark | `SetWatermark` / `ClearWatermark` |

**One place python-docx leads on content:** comments. python-docx 1.2.0 ships `document.add_comment(text, author, initials)`, `document.comments`, and `Run.mark_comment_range` — a comment anchored to a *run range*, with a rich-text body (`Comment` is a `BlockItemContainer`). FluentDocx has `AddComment` (author, initials, date) but anchors a comment to a position and carries plain text. This is a real gap, recorded rather than papered over.

---

## 4. Corrections to the v7 plan's D3 table

The plan's §D3 "What is missing, verified against the code" table named thirteen python-docx features. Its FluentDocx column was verified against the model — that part held. Its **python-docx column was not verified against python-docx's source**; two of the thirteen turn out not to be public python-docx APIs at all:

| Plan claim | Measured truth (2026-12-07) |
|---|---|
| "character spacing" listed as a python-docx feature | **Wrong.** `Font` has no character-spacing property. Its oxml layer (`CT_RPr`) declares `w:spacing` — so a document carrying it survives a python-docx round-trip — but no public setter exists to write one. FluentDocx now **leads** here. |
| "cell margins" listed as a python-docx feature | **Wrong.** The public `Table` API exposes no cell-margin property. `CT_TblPr` declares `w:tblCellMar` (round-trip survives), but nothing public writes it. FluentDocx now **leads** here. |

The other eleven held: `run.underline`, `font.strike`, `font.subscript`/`superscript`, `font.highlight_color`, `line_spacing`, `left_indent`/`first_line_indent`, tab stops, keep-with-next/widow control, row height, table style, and rowspan (via `cell.merge`) are all real, measured python-docx features — and D3.1–D3.3 landed each of them.

A third finding the comparison surfaced, not in the plan's table: **FluentDocx's own loader docstring over-promises.** `OpenXmlDocxLoader.cs:10` says it "Parses paragraphs, headings, tables, images, **hyperlinks**, lists, and document properties", but the loader has no hyperlink extraction — a `w:hyperlink` in the body is neither rebuilt as a `WordHyperlink` nor has its text recovered. Recorded here as a defect, not fixed (out of D3's scope). *(**Fixed 2026-12-07 by D4.5** — and building it exposed that the serializer wrote the wrong `r:id` too; both are fixed, with two further hyperlink findings recorded in the plan rather than silently expanded.)*

---

## 5. Remaining formatting gaps (not in D3's scope)

> **Status, 2026-12-07 — most of this list is now closed by Phase D4**
> (`docs/superpowers/plans/2026-12-06-fluentdocx-v7-plan.md`). D4.1 landed the
> underline style and the run-decoration set; D4.2 landed `right_indent`,
> `page_break_before` and the line-spacing rule; D4.3 landed cell width, table
> alignment, autofit and tab-stop leaders; D4.4 widened core properties; D4.5
> fixed the hyperlink defect the third finding below recorded. What remains is
> the architectural tail D4 deliberately deferred — **section depth**, **style
> depth** and **comment range anchoring** — plus two hyperlink findings D4.5
> recorded rather than fixed (the non-standard relationship type, and run-level
> `HyperlinkUrl` never being serialized). The list below is kept as the record of
> what the comparison found; each item's current state is the plan's.

Recorded so absence is a decision rather than an oversight:

- **Underline styles** — `WD_UNDERLINE` vs FluentDocx's single-line bool.
- **15 run decorations** — `all_caps`, `small_caps`, `double_strike`, `emboss`, `imprint`, `hidden`, `web_hidden`, `no_proof`, `outline`, `shadow`, `rtl`, `complex_script`, `math`, `spec_vanish`, `snap_to_grid`.
- **`right_indent`** — FluentDocx carries left indent only.
- **`page_break_before`** — absent.
- **Line-spacing rule** — exact/at-least heights; deliberately not added (D3.2).
- **Tab-stop leaders** — `WD_TAB_LEADER` (dots, dashes…); FluentDocx stops carry position and alignment only.
- **Cell width** (`w:tcW`) — per-cell, absent.
- **Table alignment** and **autofit** — absent.
- **Section depth** — python-docx carries per-section margins, orientation, page size, first-page/even-page headers and footers, section start type, and linked-to-previous; FluentDocx has document-global orientation and a document-global header/footer only.
- **Style depth** — python-docx exposes a styles collection with style types and a based-on hierarchy; FluentDocx has named run/paragraph styles plus D3.3's table-style inference, no hierarchy.
- **Core-properties breadth** — FluentDocx carries six (`Author`, `Title`, `Subject`, `Keywords`, `Created`, `Modified`); python-docx exposes a wider core-properties object.
- **Comment range anchoring** — python-docx 1.2.0's `mark_comment_range` and rich-text comment bodies; FluentDocx anchors to a position with plain text (§3).

---

## 6. Verdict

D3 did what it set out to do. Of the thirteen python-docx features the plan named, eleven were real and all eleven are now at parity or deliberately partial (§2, §5); the two that were not real python-docx APIs (§4) are ones FluentDocx now leads. The content asymmetry the plan called "the right conclusion" — content parity, not formatting parity — is unchanged by D3 and is now measurable on both sides (§3).

What D3 did **not** close is the long tail of formatting python-docx carries that FluentDocx does not (§5): the run-decoration set, underline styles, right indent, page-break-before, line-spacing rules, tab leaders, cell width, table alignment/autofit, section depth, and style depth. None of these was in D3's scope; each is a candidate slice if the product owner wants it, and each is `.docx`-expressible OOXML that `DocumentFormat.OpenXml` 3.5.1 already covers — no new dependency, as D3 found.

---

## Appendix — sources measured

| Source | What it gave |
|---|---|
| `python-openxml/python-docx` @ master, `text/font.py` | `Font` property set — the 27 measured run decorations; **no character-spacing property** |
| … `text/parfmt.py` | `ParagraphFormat` — alignment, indents, line spacing, keep flags, widow control, `tab_stops` (lazyproperty) |
| … `text/run.py`, `text/paragraph.py` | `Run` (`add_tab`, `add_break`, `add_picture`, `mark_comment_range`), `Paragraph` (`hyperlinks` read-only, `style`, `add_run`) |
| … `text/hyperlink.py` | `Hyperlink` is read-only — `address`, `fragment`, `runs`, `text`, `url`; no creation API |
| … `table.py` | `Table` (`style`, `alignment`, `autofit`, `columns`, `rows`, `add_column`, `add_row`), `_Row` (`height`, `height_rule`, `cells`), `_Cell` (`merge`, `grid_span`, `width`, `vertical_alignment`, `text`) — **no border, shading, cell-margin, or repeat-header property** |
| … `oxml/table.py` | `CT_TblPr` declares `w:tblBorders`, `w:shd`, `w:tblCellMar`, `w:tblStyle`; `CT_TrPr` declares `w:trHeight`, `w:tblHeader` — declared, not exposed |
| … `oxml/text/font.py` | `CT_RPr` declares `w:spacing` (character spacing) — declared, not exposed |
| … `document.py` | `Document` — `add_heading`, `add_paragraph`, `add_table`, `add_picture`, `add_section`, `add_page_break`, `add_comment`, `comments`, `core_properties`, `styles`, `sections`, `inline_shapes`, `settings` |
| … `section.py` | Per-section margins, orientation, page size, first/even-page headers & footers, start type, linked-to-previous |
| … `comments.py` | python-docx 1.2.0 comments — `add_comment(text, author, initials)`, `Comment` as a `BlockItemContainer`, `author`/`initials`/`timestamp` |
| PyPI `python-docx` JSON | Latest release **1.2.0** (checked 2026-12-07) |
| FluentDocx @ `49914c1` | `Model/` public surface (run/paragraph/table/cell/row/style/properties), `Serialization/` (serializer + loader), `WordDocument` public API |