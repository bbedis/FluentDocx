using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Default <see cref="IDocxSerializer"/> backed by the Open XML SDK. The
/// in-memory model is the source of truth; this walks it and emits a valid
/// <c>.docx</c> package. Text escaping (XML metacharacters, non-ASCII, newlines)
/// is handled by the SDK — we never hand-escape.
/// </summary>
public sealed class OpenXmlDocxSerializer : IDocxSerializer
{
    /// <inheritdoc />
    public void Serialize(WordDocument doc, Stream target)
    {
        ArgumentNullException.ThrowIfNull(doc);
        ArgumentNullException.ThrowIfNull(target);

        // WordprocessingDocument.Create owns the target stream; disposing flushes it.
        using var wordDoc = WordprocessingDocument.Create(target, WordprocessingDocumentType.Document);
        var mainDocument = wordDoc.AddMainDocumentPart();

        // A freshly created MainDocumentPart has no Document and no Body. Assign both back
        // to the part (not to a local) so the content we build is the content that gets saved.
        var document = mainDocument.Document ??= new Document();
        var body = document.Body ??= new Body();

        // Ensure a fresh Body so we control child ordering: content first, sectPr last.
        body.RemoveAllChildren();

        // Create the header/footer parts up front so every section can reference them by id.
        // OpenXml 3.x: parts are added generically via AddNewPart<T>() and addressed by the
        // relationship id resolved through GetIdOfPart(part).
        var headerPart = doc.HeaderContent is null
            ? null
            : BuildHeaderPart(mainDocument, doc.HeaderContent);
        var footerPart = doc.FooterContent is null
            ? null
            : BuildFooterPart(mainDocument, doc.FooterContent);
        var headerId = headerPart is null ? null : mainDocument.GetIdOfPart(headerPart);
        var footerId = footerPart is null ? null : mainDocument.GetIdOfPart(footerPart);

        // Emit named styles part if any styles were registered.
        StyleDefinitionsPart? stylesPart = null;
        if (doc.Styles.Count > 0)
        {
            stylesPart = mainDocument.AddNewPart<StyleDefinitionsPart>();
            var stylesDoc = new DocumentFormat.OpenXml.Wordprocessing.Styles();
            foreach (var style in doc.Styles)
            {
                var styleElement = new DocumentFormat.OpenXml.Wordprocessing.Style()
                {
                    Type = DocumentFormat.OpenXml.Wordprocessing.StyleValues.Paragraph,
                    StyleId = style.Key,
                    CustomStyle = true,
                };
                var name = new DocumentFormat.OpenXml.Wordprocessing.Name { Val = style.Key };
                styleElement.Append(name);

                var styleRunProperties = new DocumentFormat.OpenXml.Wordprocessing.StyleRunProperties();
                if (style.Value.Bold == true)  styleRunProperties.Append(new Bold());
                if (style.Value.Italic == true) styleRunProperties.Append(new Italic());
                if (style.Value.FontSize is double fontSize)
                {
                    styleRunProperties.Append(new FontSize { Val = ((int)Math.Round(fontSize * 2)).ToString() });
                }
                if (!string.IsNullOrEmpty(style.Value.FontName))
                {
                    styleRunProperties.Append(new RunFonts
                    {
                        Ascii = style.Value.FontName,
                        HighAnsi = style.Value.FontName,
                        EastAsia = style.Value.FontName,
                        ComplexScript = style.Value.FontName,
                    });
                }
                if (style.Value.Color is WordColor color)
                {
                    styleRunProperties.Append(new DocumentFormat.OpenXml.Wordprocessing.Color { Val = color.Hex });
                }
                if (styleRunProperties.ChildElements.Count > 0)
                {
                    styleElement.Append(styleRunProperties);
                }

                stylesDoc.Append(styleElement);
            }
            stylesPart.Styles = stylesDoc;
        }

        // Set document metadata.
        var pkgProps = wordDoc.PackageProperties;
        if (!string.IsNullOrEmpty(doc.PropertiesModel.Author))  pkgProps.Creator = doc.PropertiesModel.Author;
        if (!string.IsNullOrEmpty(doc.PropertiesModel.Title))   pkgProps.Title = doc.PropertiesModel.Title;
        if (!string.IsNullOrEmpty(doc.PropertiesModel.Subject))  pkgProps.Subject = doc.PropertiesModel.Subject;
        if (!string.IsNullOrEmpty(doc.PropertiesModel.Keywords)) pkgProps.Keywords = doc.PropertiesModel.Keywords;
        if (doc.PropertiesModel.Created.HasValue)  pkgProps.Created = DateTime.SpecifyKind(doc.PropertiesModel.Created.Value, DateTimeKind.Utc);
        if (doc.PropertiesModel.Modified.HasValue) pkgProps.Modified = DateTime.SpecifyKind(doc.PropertiesModel.Modified.Value, DateTimeKind.Utc);

        foreach (var element in doc.Elements)
        {
            switch (element)
            {
                case WordParagraph paragraph:
                    body.AppendChild(ToParagraph(paragraph));
                    break;

                case WordTable table:
                    body.AppendChild(ToTable(table));
                    break;

                case WordSection _:
                    // A new section on a new page. The section break lives in the w:pPr of the
                    // paragraph that *closes* the ending section; the canonical OOXML way to
                    // force a break is an (empty) paragraph whose pPr carries the sectPr.
                    body.AppendChild(ToSectionBreakParagraph(headerId, footerId));
                    break;
            }
        }

        // The final section's w:sectPr is the last child of the body.
        body.AppendChild(ToSectionProperties(nextPage: false, headerId, footerId));
        wordDoc.Save();
    }

    private static HeaderPart BuildHeaderPart(MainDocumentPart main, WordPageContent content)
    {
        var part = main.AddNewPart<HeaderPart>();
        var header = part.Header ??= new Header();
        header.AppendChild(ToPageContentParagraph(content));
        return part;
    }

    private static FooterPart BuildFooterPart(MainDocumentPart main, WordPageContent content)
    {
        var part = main.AddNewPart<FooterPart>();
        var footer = part.Footer ??= new Footer();
        footer.AppendChild(ToPageContentParagraph(content));
        return part;
    }

    private static Paragraph ToPageContentParagraph(WordPageContent content)
    {
        var paragraph = new Paragraph();

        // pPr (when present) must precede the runs; a left alignment needs no w:jc (Word's
        // default), so we only emit one for center/right.
        if (content.Alignment != PageContentAlignment.Left)
        {
            // OpenXml 3.x: w:jc is the Justification class with JustificationValues.
            var properties = new ParagraphProperties
            {
                Justification = new Justification
                {
                    Val = content.Alignment switch
                    {
                        PageContentAlignment.Center => JustificationValues.Center,
                        PageContentAlignment.Right => JustificationValues.Right,
                        _ => JustificationValues.Left,
                    },
                },
            };
            paragraph.AppendChild(properties);
        }

        foreach (var item in content.Items)
        {
            switch (item)
            {
                case WordTextItem text:
                    paragraph.AppendChild(ToRun(text.Text, bold: false, italic: false, fontSize: null, fontName: null));
                    break;

                case WordFieldItem field:
                    AppendField(paragraph, field.Kind);
                    break;
            }
        }

        return paragraph;
    }

    // The canonical complex field: a run sequence of FieldChar(begin) / FieldCode (w:instrText) /
    // FieldChar(separate) / Text(cached value) / FieldChar(end) — the form Word itself
    // produces, and the easiest to assert on round-trip (look for the w:instrText).
    private static void AppendField(Paragraph paragraph, WordFieldKind kind)
    {
        var instruction = kind == WordFieldKind.NumPages ? " NUMPAGES " : " PAGE ";
        // A sane cached value so the file is not "0 / 0" until Word refreshes the field.
        var cachedValue = "1";

        paragraph.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }));
        // OpenXml 3.x: w:instrText is the FieldCode class (InstrText was the 2.x name).
        paragraph.AppendChild(new Run(new FieldCode { Text = instruction }));
        paragraph.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }));
        paragraph.AppendChild(new Run(new Text(cachedValue) { Space = SpaceProcessingModeValues.Preserve }));
        paragraph.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
    }

    // A section break: an empty paragraph whose pPr carries a w:sectPr with
    // SectionType = nextPage plus the shared header/footer references.
    private static Paragraph ToSectionBreakParagraph(string? headerId, string? footerId)
    {
        var properties = new ParagraphProperties();
        properties.AppendChild(ToSectionProperties(nextPage: true, headerId, footerId));
        var paragraph = new Paragraph();
        paragraph.AppendChild(properties);
        return paragraph;
    }

    // Builds a w:sectPr referencing the shared header/footer parts (same id on every section,
    // so the header/footer repeats) and, when nextPage, marks a new-section-on-new-page break.
    private static SectionProperties ToSectionProperties(bool nextPage, string? headerId, string? footerId)
    {
        var sectionProperties = new SectionProperties();

        // Schema order (CT_SectPr): headerReference, footerReference, then type (SectionType).
        // OpenXml 3.x: reference ids and types are plain strings (the 2.x enums are gone).
        if (headerId is not null)
        {
            sectionProperties.AppendChild(new HeaderReference
            {
                Id = headerId,
                Type = HeaderFooterValues.Default,
            });
        }

        if (footerId is not null)
        {
            sectionProperties.AppendChild(new FooterReference
            {
                Id = footerId,
                Type = HeaderFooterValues.Default,
            });
        }

        if (nextPage)
        {
            sectionProperties.AppendChild(new SectionType { Val = SectionMarkValues.NextPage });
        }

        return sectionProperties;
    }

    private static Paragraph ToParagraph(WordParagraph p)
    {
        var paragraph = new Paragraph();
        var pPr = new ParagraphProperties();

        // Heading level → w:pStyle "HeadingN" (already in existing code via HeadingLevel).
        if (p.HeadingLevel is int level)
        {
            pPr.AppendChild(new ParagraphStyleId { Val = $"Heading{level}" });
        }

        // StyleName reference → w:pStyle.
        if (!string.IsNullOrEmpty(p.StyleName))
        {
            pPr.AppendChild(new ParagraphStyleId { Val = p.StyleName! });
        }

        // Alignment → w:jc.
        if (p.Alignment is WordAlignment alignment && alignment != WordAlignment.Left)
        {
            pPr.AppendChild(new Justification
            {
                Val = alignment switch
                {
                    WordAlignment.Center => JustificationValues.Center,
                    WordAlignment.Right => JustificationValues.Right,
                    WordAlignment.Justify => JustificationValues.Both,
                    _ => JustificationValues.Left,
                },
            });
        }

        // Spacing → w:spacing (before/after in twips = points × 20).
        if (p.SpacingBefore is double spacingBefore || p.SpacingAfter is double spacingAfter)
        {
            var spacing = new SpacingBetweenLines();
            if (p.SpacingBefore is double before) spacing.Before = ((int)Math.Round(before * 20)).ToString();
            if (p.SpacingAfter is double after)   spacing.After  = ((int)Math.Round(after  * 20)).ToString();
            pPr.AppendChild(spacing);
        }

        paragraph.AppendChild(pPr);

        // Walk runs — at least one always exists (degenerate single-run).
        // Distinguish builder-path (Runs populated by WordRunBuilder) from text-path (default empty run).
        bool isBuilderPath = p.Runs.Any(r => !string.IsNullOrEmpty(r.Text));

        foreach (var run in p.Runs)
        {
            var rPr = new RunProperties();
            if (!isBuilderPath)
            {
                // Paragraph-level formatting — apply to each run (usually just one).
                if (p.Bold)  rPr.AppendChild(new Bold());
                if (p.Italic) rPr.AppendChild(new Italic());
                if (p.FontSize is double fontSize)
                    rPr.AppendChild(new FontSize { Val = ((int)Math.Round(fontSize * 2)).ToString() });
                if (!string.IsNullOrEmpty(p.FontName))
                    rPr.AppendChild(new RunFonts
                    {
                        Ascii = p.FontName, HighAnsi = p.FontName, EastAsia = p.FontName, ComplexScript = p.FontName,
                    });
            }
            else
            {
                // Run-level formatting (set by WordRunBuilder).
                if (run.Bold)  rPr.AppendChild(new Bold());
                if (run.Italic) rPr.AppendChild(new Italic());
                if (run.FontSize is double fontSize)
                    rPr.AppendChild(new FontSize { Val = ((int)Math.Round(fontSize * 2)).ToString() });
                if (!string.IsNullOrEmpty(run.FontName))
                    rPr.AppendChild(new RunFonts
                    {
                        Ascii = run.FontName, HighAnsi = run.FontName, EastAsia = run.FontName, ComplexScript = run.FontName,
                    });
                if (run.Color is WordColor color)
                    rPr.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.Color { Val = color.Hex });
            }

            var runElement = new Run();
            if (rPr.ChildElements.Count > 0) runElement.AppendChild(rPr);
            runElement.AppendChild(new Text(run.Text ?? string.Empty) { Space = SpaceProcessingModeValues.Preserve });
            paragraph.AppendChild(runElement);
        }

        return paragraph;
    }

    private static Run ToRun(string text, bool bold, bool italic, double? fontSize, string? fontName)
    {
        var run = new Run();

        var props = new RunProperties();
        if (bold)
        {
            props.Bold = new Bold();
        }

        if (italic)
        {
            props.Italic = new Italic();
        }

        if (fontSize is double size)
        {
            // w:sz is measured in half-points (12pt -> 24); Open XML 3.x types
            // FontSize.Val as a StringValue, so the number is passed as a string.
            var halfPoints = (int)Math.Round(size * 2);
            props.FontSize = new FontSize { Val = halfPoints.ToString() };
        }

        if (!string.IsNullOrEmpty(fontName))
        {
            // The run font is w:rFonts (RunFonts). Open XML 3.x renamed the per-script
            // family properties: HAnsi -> HighAnsi, EastAsian -> EastAsia, Cs ->
            // ComplexScript (Ascii keeps its name). All are StringValue, so the
            // implicit string conversion applies.
            props.RunFonts = new RunFonts
            {
                Ascii = fontName,
                HighAnsi = fontName,
                EastAsia = fontName,
                ComplexScript = fontName,
            };
        }

        if (props.ChildElements.Count > 0)
        {
            run.AppendChild(props);
        }

        run.AppendChild(new Text(text ?? string.Empty) { Space = SpaceProcessingModeValues.Preserve });
        return run;
    }

    private static Table ToTable(WordTable table)
    {
        var maxColumns = table.Rows.Count == 0 ? 0 : table.Rows.Max(r => r.Cells.Count);

        // --- Table grid (column definitions) ---
        double[] finalWidths = maxColumns > 0
            && table.ColumnWidthValues.Count == maxColumns
                ? table.ColumnWidthValues.ToArray()
                : Enumerable.Repeat(3000, maxColumns).Select(x => (double)x).ToArray(); // twips default

        var tableGrid = new TableGrid();
        for (var i = 0; i < maxColumns; i++)
            tableGrid.AppendChild(new GridColumn { Width = ((int)Math.Round(finalWidths[i])).ToString() });

        // --- Borders ---
        BorderValues borderVal = table.BorderStyle switch
        {
            WordBorder.Single => BorderValues.Single,
            WordBorder.Double => BorderValues.Double,
            WordBorder.Dashed => BorderValues.DashSmallGap,
            WordBorder.Dotted => BorderValues.DotDash,
            WordBorder.Thick => BorderValues.Thick,
            _ => BorderValues.None,
        };
        string borderClr = table.BorderColor?.Hex ?? "000000";

        TableBorders tblBorders;
        if (borderVal != BorderValues.None)
        {
            Border mkBorder() => new Border { Val = borderVal, Color = borderClr, Size = 4 };
            Border mkNoBorder() => new Border { Val = BorderValues.None, Color = "auto", Size = 0 };
            tblBorders = new(
                mkBorder(), mkBorder(), mkBorder(), mkBorder(),
                maxColumns > 1 ? mkBorder() : mkNoBorder(),
                maxColumns > 1 ? mkBorder() : mkNoBorder());
        }
        else
        {
            Border mkNoBorder() => new Border { Val = BorderValues.None, Color = "auto", Size = 0 };
            tblBorders = new(mkNoBorder(), mkNoBorder(), mkNoBorder(), mkNoBorder(), mkNoBorder(), mkNoBorder());
        }

        // --- Column widths (points → twips) if specified, else reuse tableGrid ---
        DocumentFormat.OpenXml.Wordprocessing.TableGrid? widthGrid = null;
        if (table.ColumnWidthValues.Count > 0 && table.ColumnWidthValues.Count == maxColumns)
        {
            widthGrid = new TableGrid();
            foreach (var w in table.ColumnWidthValues)
                widthGrid.AppendChild(new GridColumn { Width = ((int)Math.Round(w * 20)).ToString() });
        }

        // --- Build table ---
        var ooxmlTable = new Table();
        // Use widthGrid if available, else the default tableGrid.
        ooxmlTable.AppendChild(widthGrid ?? tableGrid);

        var tblProps = new DocumentFormat.OpenXml.Wordprocessing.TableProperties();
        tblProps.AppendChild(tblBorders);
        // widthGrid already appended above as the table's grid — no need to re-add.
        ooxmlTable.AppendChild(tblProps);

        // --- Rows ---
        var hasHeader = table.HasRepeatHeader;

        if (table.Rows.Count == 0)
        {
            // Empty table — still emit a valid (empty) structure.
            ooxmlTable.AppendChild(new TableRow(
                new TableCell(new Paragraph(new Run(new Text(string.Empty))))));
            return ooxmlTable;
        }

        foreach (var row in table.Rows)
        {
            var ooxmlRow = new TableRow();

            if (hasHeader && row == table.Rows.First())
            {
                hasHeader = false;
                var rowProps = new DocumentFormat.OpenXml.Wordprocessing.TableRowProperties();
                rowProps.AppendChild(new TableHeader()); // presence alone = repeat header in OOXML
                ooxmlRow.PrependChild(rowProps);
            }

            foreach (var cell in row.Cells)
            {
                var ooxmlCell = ToCell(cell, maxColumns);

                if (cell.ColSpan > 1 || cell.VerticalAlignment.HasValue)
                {
                    var cellProps = new DocumentFormat.OpenXml.Wordprocessing.TableCellProperties();
                    if (cell.ColSpan > 1) cellProps.AppendChild(new GridSpan { Val = cell.ColSpan });
                    if (cell.VerticalAlignment.HasValue)
                    {
                        // Use string-based approach; the OOXML schema accepts strings for vertical alignment.
                        var vert = cell.VerticalAlignment.Value switch
                        {
                            WordVerticalAlignment.Top => "top",
                            WordVerticalAlignment.Center => "center",
                            _ => "bottom",
                        };
                        // Use TableCellVerticalAlignment with typed enum values.
                        var va = new DocumentFormat.OpenXml.Wordprocessing.TableCellVerticalAlignment();
                        va.Val = cell.VerticalAlignment.Value switch
                        {
                            WordVerticalAlignment.Top => DocumentFormat.OpenXml.Wordprocessing.TableVerticalAlignmentValues.Top,
                            WordVerticalAlignment.Center => DocumentFormat.OpenXml.Wordprocessing.TableVerticalAlignmentValues.Center,
                            _ => DocumentFormat.OpenXml.Wordprocessing.TableVerticalAlignmentValues.Bottom,
                        };
                        cellProps.AppendChild(va);
                    }
                    ooxmlCell.PrependChild(cellProps);
                }

                ooxmlRow.AppendChild(ooxmlCell);
            }

            for (var i = row.Cells.Count; i < maxColumns; i++)
                ooxmlRow.AppendChild(ToCell(new WordCell(string.Empty), 0));

            ooxmlTable.AppendChild(ooxmlRow);
        }

        return ooxmlTable;
    }

    private static TableCell ToCell(WordCell cell, int maxColumns)
    {
        var paragraph = new Paragraph();
        paragraph.AppendChild(ToRun(cell.Text, cell.Bold, italic: false, fontSize: null, fontName: null));

        var tableCell = new TableCell();
        tableCell.AppendChild(paragraph);

        if (cell.ShadeColor is WordColor shadeColor)
        {
            // Shading must be on the cell's tcPr, not on the paragraph.
            var shdProp = new DocumentFormat.OpenXml.Wordprocessing.TableCellProperties();
            shdProp.AppendChild(new Shading
            {
                Val = ShadingPatternValues.Clear,
                Fill = shadeColor.Hex,
            });
            tableCell.PrependChild(shdProp);
        }

        return tableCell;
    }
}
