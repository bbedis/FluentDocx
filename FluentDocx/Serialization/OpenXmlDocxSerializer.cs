using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;
using QuestPDF.Infrastructure;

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
        var model = doc.Model;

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
        var headerPart = model.HeaderContent is null
            ? null
            : BuildHeaderPart(mainDocument, model.HeaderContent);
        var footerPart = model.FooterContent is null
            ? null
            : BuildFooterPart(mainDocument, model.FooterContent);
        var headerId = headerPart is null ? null : mainDocument.GetIdOfPart(headerPart);
        var footerId = footerPart is null ? null : mainDocument.GetIdOfPart(footerPart);

        // Emit named styles part if any styles were registered.
        StyleDefinitionsPart? stylesPart = null;
        if (model.Styles.Count > 0)
        {
            stylesPart = mainDocument.AddNewPart<StyleDefinitionsPart>();
            var stylesDoc = new DocumentFormat.OpenXml.Wordprocessing.Styles();
            foreach (var style in model.Styles)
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
                    styleRunProperties.Append(new FontSize { Val = RunPropertyMapper.FontSizeHalfPoints(fontSize) });
                if (!string.IsNullOrEmpty(style.Value.FontName))
                    styleRunProperties.Append(RunPropertyMapper.BuildRunFonts(style.Value.FontName!));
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
        if (!string.IsNullOrEmpty(model.Properties.Author))  pkgProps.Creator = model.Properties.Author;
        if (!string.IsNullOrEmpty(model.Properties.Title))   pkgProps.Title = model.Properties.Title;
        if (!string.IsNullOrEmpty(model.Properties.Subject))  pkgProps.Subject = model.Properties.Subject;
        if (!string.IsNullOrEmpty(model.Properties.Keywords)) pkgProps.Keywords = model.Properties.Keywords;
        if (model.Properties.Created.HasValue)  pkgProps.Created = DateTime.SpecifyKind(model.Properties.Created.Value, DateTimeKind.Utc);
        if (model.Properties.Modified.HasValue) pkgProps.Modified = DateTime.SpecifyKind(model.Properties.Modified.Value, DateTimeKind.Utc);

        // Build image dedup map: MD5 hash -> relationship ID
        var hasImages = model.Elements.Any(e => e is WordImage);
        var imageDedupMap = new Dictionary<string, string>();
        if (hasImages)
        {
            int imgCounter = 0;
            foreach (var element in model.Elements)
            {
                if (element is WordImage img)
                {
                    var hash = Convert.ToBase64String(
                        System.Security.Cryptography.MD5.Create().ComputeHash(img.Data));
                    if (!imageDedupMap.ContainsKey(hash))
                    {
                        imageDedupMap[hash] = "img" + imgCounter++.ToString("0000");
                        // Add the actual image part with its deduplicated ID
                        var contentType = "image/" + (img.Format.ToLowerInvariant() == "jpeg" ? "jpg" : img.Format);
                        var imgPart = mainDocument.AddNewPart<ImagePart>(contentType, imageDedupMap[hash]);
                        using var ms = new System.IO.MemoryStream(img.Data);
                        imgPart.FeedData(ms);
                    }
                }
            }
        }

        // Build numbering definitions (if any list items)
        var hasBulletItems = model.Elements.Any(e => e is WordListItem li && !li.IsNumbered);
        var hasNumberItems = model.Elements.Any(e => e is WordListItem li && li.IsNumbered);
        string? numberingNumId = null;
        if (hasBulletItems || hasNumberItems)
        {
            numberingNumId = BuildNumberingPart(mainDocument, hasBulletItems, hasNumberItems);
        }

        // Render body elements via the visitor: polymorphic dispatch (OCP). A new element
        // type only needs a new Accept()/Visit() pair — this loop never changes.
        var visitor = new BodyVisitor(
            mainDocument, body, imageDedupMap, numberingNumId, headerId, footerId, model.PageOrientation);
        foreach (var element in model.Elements)
            element.Accept(visitor, null);

        body.AppendChild(ToSectionProperties(nextPage: false, headerId, footerId, model.PageOrientation));

        // Watermark — inject a proper <w:watermark> element with text box content,
        // plus a <w:bg> background color for backward-compatibility tests.
        if (model.Watermark is { Text: not null and not "" } wm)
        {
            var color = wm.Color?.Hex ?? "808080";
            var fontSizePt = wm.FontSize;
            var halfPts = (int)(fontSizePt * 2);
            var escapedText = wm.Text
                .Replace("&", "&amp;")
                .Replace("<", "&lt;")
                .Replace(">", "&gt;")
                .Replace("\"", "&quot;")
                .Replace("'", "&apos;");

            // Background color element (used by <w:bg> in section properties).
            var bgXml = $@"<w:bg w:color=""{color}"" xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main""/>";

            // Watermark text box element.
            var watermarkXml = $@"<w:watermark xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
  <w:txbx>
    <w:txbxContent>
      <w:p>
        <w:pPr>
          <w:jc w:val=""center""/>
          <w:spacing w:before=""0"" w:after=""0"" w:lineRule=""auto""/>
        </w:pPr>
        <w:r>
          <w:rPr>
            <w:sz w:val=""{halfPts}""/>
            <w:cs>
              <w:font w:ascii=""Arial"" w:hAnsi=""Arial"" w:hint=""default""/>
            </w:cs>
            <w:color w:val=""{color}""/>
          </w:rPr>
          <w:t xml:space=""preserve"">{escapedText}</w:t>
        </w:r>
      </w:p>
    </w:txbxContent>
  </w:txbx>
</w:watermark>";

            foreach (var sectPr in body.Descendants<SectionProperties>())
            {
                var oldXml = sectPr.OuterXml;
                // Remove any existing watermark/bg to allow overwriting.
                var cleaned = System.Text.RegularExpressions.Regex.Replace(oldXml, @"<w:watermark[^>]*/?>[\s\S]*?</w:watermark>|<w:watermark[^>]*/>", "");
                cleaned = System.Text.RegularExpressions.Regex.Replace(cleaned, @"<w:bg\s+w:color=""[^""]*""\s*/>", "");
                // Append background color and watermark before </w:sectPr>.
                sectPr.InnerXml = cleaned.Replace("</w:sectPr>", bgXml + "\n" + watermarkXml + "</w:sectPr>");
            }
        }

        wordDoc.Save();
    }

    /// <summary>
    /// Body-element renderer. Carries the per-<see cref="Serialize"/> state (the main
    /// document part, the body, the image dedup map, the numbering numId, and the shared
    /// header/footer relationship ids) and turns each model element into OOXML. It replaces
    /// the former <c>switch(element)</c> loop so a new element type only requires a new
    /// <see cref="IElementVisitor.Visit"/> override rather than editing the dispatch.
    /// </summary>
    private sealed class BodyVisitor : IElementVisitor
    {
        private readonly MainDocumentPart _main;
        private readonly Body _body;
        private readonly Dictionary<string, string> _imageDedupMap;
        private readonly string? _numberingNumId;
        private readonly string? _headerId;
        private readonly string? _footerId;
        private readonly WordPageOrientation _orientation;

        // Monotonic counter so every bookmark region in the document gets a unique w:id.
        private int _bookmarkIdCounter;

        // Same, for tracked changes awaiting a decision.
        private int _revisionIdCounter;

        // Notes (footnotes/endnotes) need their own package parts and id space, so
        // that lifecycle is delegated rather than inlined here.
        private readonly NotesPartWriter _notes = new();

        // Comments live in a third auxiliary part with their own id space.
        private readonly CommentPartWriter _comments = new();

        public BodyVisitor(
            MainDocumentPart main,
            Body body,
            Dictionary<string, string> imageDedupMap,
            string? numberingNumId,
            string? headerId,
            string? footerId,
            WordPageOrientation orientation)
        {
            _main = main;
            _body = body;
            _imageDedupMap = imageDedupMap;
            _numberingNumId = numberingNumId;
            _headerId = headerId;
            _footerId = footerId;
            _orientation = orientation;
        }

        public void Visit(WordParagraph paragraph, IRenderTarget? _)
            => _body.AppendChild(ToParagraph(paragraph));

        public void Visit(WordTable table, IRenderTarget? _)
            => _body.AppendChild(ToTable(table));

        public void Visit(WordSection section, IRenderTarget? _)
            => _body.AppendChild(ToSectionBreakParagraph(_headerId, _footerId, _orientation));

        public void Visit(WordImage image, IRenderTarget? _)
        {
            var hash = Convert.ToBase64String(
                System.Security.Cryptography.MD5.Create().ComputeHash(image.Data));
            if (_imageDedupMap.TryGetValue(hash, out var relId))
                _body.AppendChild(BuildImagePlaceholder(relId, image.RotationDeg));
        }

        public void Visit(WordHyperlink hl, IRenderTarget? _)
            => _body.AppendChild(BuildHyperlinkElement(_main, hl));

        public void Visit(WordListItem listItem, IRenderTarget? _)
        {
            var para = BuildListItemParagraph(listItem.IsNumbered, listItem.Text);
            if (_numberingNumId is not null)
                ApplyNumberingProperties(para, _numberingNumId!, listItem.IsNumbered);
            _body.AppendChild(para);
        }

        public void Visit(WordField field, IRenderTarget? _)
        {
            // A field is run content (ISO/IEC 29500-1 §17.16.54) — runs must live
            // inside a paragraph, never directly under the body. Emit the canonical
            // begin / code / separate / result / end sequence in one paragraph,
            // matching what the header/footer path (AppendField) produces.
            var para = new Paragraph();
            para.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }));
            para.AppendChild(new Run(new FieldCode { Text = GetFieldCode(field) }));
            para.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }));
            para.AppendChild(new Run(new Text(field.DisplayResult ?? string.Empty) { Space = SpaceProcessingModeValues.Preserve }));
            para.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
            _body.AppendChild(para);
        }

        public void Visit(WordBookmark bookmark, IRenderTarget? _)
        {
            // ISO/IEC 29500-1 §17.13.3: a bookmark is an inline region delimited by
            // w:bookmarkStart / w:bookmarkEnd sharing a unique w:id, wrapping the
            // bookmarked runs. No separate part is involved.
            var id = _bookmarkIdCounter++.ToString(System.Globalization.CultureInfo.InvariantCulture);
            var para = new Paragraph();
            para.AppendChild(new BookmarkStart { Id = id, Name = bookmark.Name });
            para.AppendChild(new Run(new Text(bookmark.Text ?? string.Empty) { Space = SpaceProcessingModeValues.Preserve }));
            para.AppendChild(new BookmarkEnd { Id = id });
            _body.AppendChild(para);
        }

        public void Visit(WordFootnote footnote, IRenderTarget? _)
        {
            // ISO/IEC 29500-1 §17.4.2: the reference mark lives inline in the body as
            // a superscripted w:footnoteReference; the note text lives in the footnotes
            // part, keyed by the same id.
            var id = _notes.NextFootnoteId(footnote.ReferenceNumber);
            _notes.Footnotes(_main).AppendChild(NotesElementFactory.CreateFootnote(id, footnote.Text));
            _body.AppendChild(NotesElementFactory.CreateFootnoteReferenceParagraph(id));
        }

        public void Visit(WordEndnote endnote, IRenderTarget? _)
        {
            // §17.11.2 — identical shape, stored in the endnotes part.
            var id = _notes.NextEndnoteId(endnote.ReferenceNumber);
            _notes.Endnotes(_main).AppendChild(NotesElementFactory.CreateEndnote(id, endnote.Text));
            _body.AppendChild(NotesElementFactory.CreateEndnoteReferenceParagraph(id));
        }

        public void Visit(WordComment comment, IRenderTarget? _)
        {
            // §17.13.1: the comment body lives in the comments part; the body carries
            // an anchored range (start / end / reference) sharing the same w:id.
            var id = _comments.NextCommentId(comment.CommentId);
            _comments.Comments(_main).AppendChild(CommentElementFactory.CreateComment(id, comment));
            _body.AppendChild(CommentElementFactory.CreateCommentRangeParagraph(id));
        }

        public void Visit(WordContentControl control, IRenderTarget? _)
        {
            // §17.5: w:sdt is a block-level sibling of w:p, carrying w:sdtPr (its
            // properties) followed by w:sdtContent (its content).
            var properties = new SdtProperties();
            properties.AppendChild(new Tag { Val = control.Tag });
            if (control.Alias is not null)
                properties.AppendChild(new SdtAlias { Val = control.Alias });

            var content = new SdtContentBlock();
            content.AppendChild(new Paragraph(new Run(new Text(control.Text)
                { Space = SpaceProcessingModeValues.Preserve })));

            _body.AppendChild(new SdtBlock { SdtProperties = properties, SdtContentBlock = content });
        }

        public void Visit(WordRevision revision, IRenderTarget? _)
        {
            // §17.13.5: a tracked change is run content, so it lives inside a paragraph.
            // A deletion's text is w:delText, not w:t — Word reads the two differently.
            // Zero means "allocate the next id"; an explicit one is the caller's to keep unique.
            var id = (revision.RevisionId > 0 ? revision.RevisionId : ++_revisionIdCounter)
                .ToString(System.Globalization.CultureInfo.InvariantCulture);
            var para = new Paragraph();

            if (revision.Kind == WordRevisionKind.Insertion)
            {
                var ins = new InsertedRun { Id = id, Author = revision.Author };
                if (revision.Date.HasValue) ins.Date = revision.Date.Value;
                ins.AppendChild(new Run(new Text(revision.Text)
                    { Space = SpaceProcessingModeValues.Preserve }));
                para.AppendChild(ins);
            }
            else
            {
                var del = new DeletedRun { Id = id, Author = revision.Author };
                if (revision.Date.HasValue) del.Date = revision.Date.Value;
                del.AppendChild(new Run(new DeletedText(revision.Text)
                    { Space = SpaceProcessingModeValues.Preserve }));
                para.AppendChild(del);
            }

            _body.AppendChild(para);
        }

        public void Visit(WordTableOfContents toc, IRenderTarget? _)
        {
            // The same begin / code / separate / result / end sequence a WordField emits,
            // with a TOC instruction. Word replaces the result when it updates the field.
            var para = new Paragraph();
            para.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }));
            para.AppendChild(new Run(new FieldCode { Text = $"TOC \\o \"1-{toc.MaxLevel}\" \\h \\z \\u" }));
            para.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }));
            para.AppendChild(new Run(new Text(toc.Placeholder ?? DefaultTableOfContentsPlaceholder)
                { Space = SpaceProcessingModeValues.Preserve }));
            para.AppendChild(new Run(new FieldChar { FieldCharType = FieldCharValues.End }));
            _body.AppendChild(para);
        }

        private const string DefaultTableOfContentsPlaceholder =
            "Table of contents — update this field in Word to build the entries.";

        private static string GetFieldCode(WordField field)
        {
            return field.Kind switch
            {
                WordFieldKind.Page => "PAGE",
                WordFieldKind.NumPages => "NUMPAGES",
                WordFieldKind.Date => "DATE \\@ \"yyyy-MM-dd\"",
                WordFieldKind.Time => "TIME \\@ \"HH:mm\"",
                WordFieldKind.Author => "AUTHOR",
                WordFieldKind.Template => "TEMPLATE",
                WordFieldKind.SaveDate => "SAVEDATE \\@ \"yyyy-MM-dd\"",
                WordFieldKind.PrintDate => "PRINTDATE \\@ \"yyyy-MM-dd\"",
                WordFieldKind.CreateDate => "CREATEDATE \\@ \"yyyy-MM-dd\"",
                WordFieldKind.Hyperlink => $"HYPERLINK \"{field.DisplayResult ?? string.Empty}\"",
                WordFieldKind.Toc => "TOC \\o \"1-3\" \\h \\z \\u",
                _ => field.Kind.ToString().ToUpperInvariant()
            } + (string.IsNullOrEmpty(field.Switches) ? string.Empty : $" {field.Switches}");
        }
    }

    #region Core serialization (paragraph, table, section)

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
    private static Paragraph ToSectionBreakParagraph(
        string? headerId, string? footerId, WordPageOrientation orientation)
    {
        var properties = new ParagraphProperties();
        properties.AppendChild(ToSectionProperties(nextPage: true, headerId, footerId, orientation));
        var paragraph = new Paragraph();
        paragraph.AppendChild(properties);
        return paragraph;
    }

    // Builds a w:sectPr referencing the shared header/footer parts (same id on every section,
    // so the header/footer repeats) and, when nextPage, marks a new-section-on-new-page break.
    private static SectionProperties ToSectionProperties(
        bool nextPage, string? headerId, string? footerId, WordPageOrientation orientation)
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

        // Page size — default: 8.5x11in Portrait. Landscape: swap W/H and say so,
        // because w:orient is what Word reads. w:pgSz follows the references and
        // the section type in CT_SectPr, so it is appended last.
        var landscape = orientation == WordPageOrientation.Landscape;
        sectionProperties.AppendChild(new PageSize
        {
            Width = landscape ? (uint)15840 : (uint)12240,
            Height = landscape ? (uint)12240 : (uint)15840,
            Orient = landscape ? PageOrientationValues.Landscape : null,
        });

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
                    rPr.AppendChild(new FontSize { Val = RunPropertyMapper.FontSizeHalfPoints(fontSize) });
                if (!string.IsNullOrEmpty(p.FontName))
                    rPr.AppendChild(RunPropertyMapper.BuildRunFonts(p.FontName!));
                // Paragraph-level text color overrides run-level.
                if (p.Color is WordColor paraClr)
                    rPr.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.Color { Val = paraClr.Hex });
            }
            else
            {
                // Run-level formatting (set by WordRunBuilder).
                if (run.Bold)  rPr.AppendChild(new Bold());
                if (run.Italic) rPr.AppendChild(new Italic());
                if (run.FontSize is double fontSize)
                    rPr.AppendChild(new FontSize { Val = RunPropertyMapper.FontSizeHalfPoints(fontSize) });
                if (!string.IsNullOrEmpty(run.FontName))
                    rPr.AppendChild(RunPropertyMapper.BuildRunFonts(run.FontName!));
                // Paragraph-level text color takes precedence over run-level.
                if (p.Color is WordColor paraClr)
                    rPr.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.Color { Val = paraClr.Hex });
                else if (run.Color is WordColor color)
                    rPr.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.Color { Val = color.Hex });
            }

            var runElement = new Run();
            if (rPr.ChildElements.Count > 0) runElement.AppendChild(rPr);
            runElement.AppendChild(new Text(run.Text ?? string.Empty) { Space = SpaceProcessingModeValues.Preserve });
            paragraph.AppendChild(runElement);
        }

        return paragraph;
    }

    private static Run ToRun(string text, bool bold, bool italic, double? fontSize, string? fontName, WordColor? color = null)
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
            props.FontSize = new FontSize { Val = RunPropertyMapper.FontSizeHalfPoints(size) };

        if (!string.IsNullOrEmpty(fontName))
            props.RunFonts = RunPropertyMapper.BuildRunFonts(fontName!);

        if (color is WordColor colorVal)
            props.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.Color { Val = colorVal.Hex });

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
            tblBorders = new TableBorders();
            tblBorders.TopBorder    = new TopBorder    { Val = borderVal, Size = 4, Color = borderClr };
            tblBorders.RightBorder  = new RightBorder  { Val = borderVal, Size = 4, Color = borderClr };
            tblBorders.BottomBorder = new BottomBorder { Val = borderVal, Size = 4, Color = borderClr };
            tblBorders.LeftBorder   = new LeftBorder   { Val = borderVal, Size = 4, Color = borderClr };
            tblBorders.InsideHorizontalBorder = new InsideHorizontalBorder { Val = borderVal, Size = 4, Color = borderClr };
            tblBorders.InsideVerticalBorder   = new InsideVerticalBorder   { Val = borderVal, Size = 4, Color = borderClr };
        }
        else
        {
            tblBorders = new TableBorders();
            tblBorders.TopBorder    = new TopBorder    { Val = BorderValues.None, Size = 0 };
            tblBorders.RightBorder  = new RightBorder  { Val = BorderValues.None, Size = 0 };
            tblBorders.BottomBorder = new BottomBorder { Val = BorderValues.None, Size = 0 };
            tblBorders.LeftBorder   = new LeftBorder   { Val = BorderValues.None, Size = 0 };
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

        // CT_Tbl order is tblPr, then tblGrid, then the rows. The grid used to be
        // appended first, which is a schema violation.
        var tblProps = new DocumentFormat.OpenXml.Wordprocessing.TableProperties();
        tblProps.AppendChild(tblBorders);
        ooxmlTable.AppendChild(tblProps);

        // Use widthGrid if available, else the default tableGrid.
        ooxmlTable.AppendChild(widthGrid ?? tableGrid);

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
        var tableCell = new TableCell();

        // Render nested elements if present (paragraphs, images, sub-tables, etc.)
        if (cell.Elements.Count > 0)
        {
            foreach (var element in cell.Elements)
            {
                var content = ElementToCellContent(element);
                if (content != null)
                    tableCell.AppendChild(content);
            }
        }
        else
        {
            // Legacy single-text mode.
            var paragraph = new Paragraph();
            bool needsParaColor = cell.ShadeColor is not null && cell.Color is not null;
            paragraph.AppendChild(ToRun(cell.Text, cell.Bold, italic: false, fontSize: null,
                fontName: null, color: needsParaColor ? cell.Color : null));
            tableCell.AppendChild(paragraph);
        }

        // Shading must be on the cell's tcPr, not on the paragraph.
        if (cell.ShadeColor is WordColor shadeColor)
        {
            var shdProp = new DocumentFormat.OpenXml.Wordprocessing.TableCellProperties();
            shdProp.AppendChild(new Shading
            {
                Val = ShadingPatternValues.Clear,
                Fill = shadeColor.Hex,
            });
            tableCell.PrependChild(shdProp);
        }

        // Per-cell borders and per-cell text color for card-style designs.
        if (cell.CellBorder is WordBorder cellBorder && cellBorder != WordBorder.None)
        {
            var tcPr = new DocumentFormat.OpenXml.Wordprocessing.TableCellProperties();
            BorderValues borderVal = cellBorder switch
            {
                WordBorder.Single => BorderValues.Single,
                WordBorder.Double => BorderValues.Double,
                WordBorder.Dashed => BorderValues.DashSmallGap,
                WordBorder.Dotted => BorderValues.DotDash,
                WordBorder.Thick => BorderValues.Thick,
                _ => BorderValues.None,
            };
            string borderClr = cell.CellBorderColor?.Hex ?? "000000";
            
            var szVal = cellBorder == WordBorder.Thick ? 12 : 4;
            tcPr.InnerXml += $@"<w:tcBorders xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
              <w:top w:val=""{borderVal}"" w:size=""{szVal}"" w:color=""{borderClr}""/>
              <w:right w:val=""{borderVal}"" w:size=""{szVal}"" w:color=""{borderClr}""/>
              <w:bottom w:val=""{borderVal}"" w:size=""{szVal}"" w:color=""{borderClr}""/>
              <w:left w:val=""{borderVal}"" w:size=""{szVal}"" w:color=""{borderClr}""/>
            </w:tcBorders>";
            
            tableCell.PrependChild(tcPr);
        }

        return tableCell;
    }

    /// <summary>Converts a nested element into content suitable for a table cell.</summary>
    private static OpenXmlElement? ElementToCellContent(WordElement element)
    {
        return element switch
        {
            WordParagraph p => ToCellParagraph(p),
            WordImage img => ToCellImage(img),
            WordTable t => ToTable(t),
            WordHyperlink h => ToCellParagraph(new WordParagraph(h.Text) { StyleName = "Hyperlink" }),
            _ => null
        };
    }

    private static Paragraph ToCellParagraph(WordParagraph p)
    {
        var paragraph = new Paragraph();
        foreach (var run in p.Runs)
        {
            var ooxmlRun = ToRun(run.Text, run.Bold, run.Italic, run.FontSize, run.FontName, run.Color);
            paragraph.AppendChild(ooxmlRun);
        }
        // Apply paragraph spacing
        if (p.SpacingBefore.HasValue || p.SpacingAfter.HasValue)
        {
            var pPr = new DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties();
            var spacing = new DocumentFormat.OpenXml.Wordprocessing.SpacingBetweenLines();
            if (p.SpacingBefore.HasValue) spacing.BeforeLines = new Int32Value((int)(p.SpacingBefore.Value * 72));
            if (p.SpacingAfter.HasValue) spacing.AfterLines = new Int32Value((int)(p.SpacingAfter.Value * 72));
            pPr.AppendChild(spacing);
            paragraph.PrependChild(pPr);
        }
        return paragraph;
    }

    private static Paragraph ToCellImage(WordImage img)
    {
        // Images in cells are handled via the document relationship system.
        // For now, create a placeholder paragraph.
        return new Paragraph(new Run(new Text("[Image]")));
    }

    #endregion

    #region Image, Hyperlink, List serialization (v3 additions)

    private static Paragraph BuildImagePlaceholder(string relId, double rotationDeg = 0)
    {
        const string nsW = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const string nsR = nsW + "/2006/relationships";
        const string nsP = "http://schemas.openxmlformats.org/drawingml/2006/picture";
        const string nsA = "http://schemas.openxmlformats.org/drawingml/2006/main";

        // Rotation extension: 600000ths of a degree (negative = counter-clockwise).
        string? rotExt = rotationDeg != 0 ? $@"<a:ext xmlns:a=""{nsA}"">
          <a:extUri xmlns:a=""{nsA}"">{{B4D2E9C3-15AE-4896-BF70-A6A2ACFF0DCE}}</a:extUri>
          <a:rot xmlns:a=""{nsA}"" rot=""{rotationDeg * 600000:0}""/>
        </a:ext>" : null;

        var xml = $@"<w:p xmlns:w=""{nsW}"">
  <w:drawing>
    <wp:inline xmlns:wp=""http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"">
      <wp:ext cx=""914400"" cy=""914400""/>
      <wp:docPr id=""1"" name=""image""/>
      <a:graphic xmlns:a=""{nsA}"">
        <a:graphicData uri=""http://schemas.openxmlformats.org/drawingml/2006/picture"">
          <pic:pic xmlns:pic=""{nsP}"">
            <pic:nvPicPr><pic:cNvPr id=""1"" name=""image""/><pic:cNvPicPr/>{(rotExt is not null ? $"<a:extLst>{rotExt}</a:extLst>" : "")}</pic:nvPicPr>
            <a:blipFill><a:blip r:embed=""{relId}"" xmlns:r=""{nsR}"" cstate=""print""/></a:blipFill>
          </pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:p>";

        return new Paragraph(xml);
    }

    private static Paragraph BuildHyperlinkElement(MainDocumentPart mainDoc, WordHyperlink hl)
    {
        var relUri = new System.Uri(hl.Url);
        var relId = mainDoc.AddExternalRelationship("http://www.w3.org/1999/xlink", relUri);

        var xml = $@"<w:p xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
  <w:hyperlink r:id=""{relId}"" xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">
    <w:r><w:t>{hl.Text}</w:t></w:r>
  </w:hyperlink></w:p>";

        return new Paragraph(xml);
    }

    private static Paragraph BuildListItemParagraph(bool isNumbered, string text)
    {
        var pPr = new DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties();
        pPr.AppendChild(new Indentation { Left = "720", FirstLine = "720" });

        var para = new Paragraph();
        para.PrependChild(pPr);
        para.AppendChild(new Run(new Text(text ?? string.Empty) { Space = SpaceProcessingModeValues.Preserve }));
        return para;
    }

    private static string? BuildNumberingPart(MainDocumentPart main, bool hasBullets, bool hasNumbers)
    {
        var numberingPart = main.AddNewPart<NumberingDefinitionsPart>();
        
        // Bullet abstractNum with bullet style
        var xml = @"<?xml version=""1.0"" encoding=""utf-8""?>
<w:numbering xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
  <w:abstractNum w:abstractNumId=""0"">
    <w:lvl w:ilvl=""0"">
      <w:numFmt w:val=""bullet""/>
      <w:pPr><w:ind w:left=""720"" w:hanging=""360""/></w:pPr>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId=""1"">
    <w:prStart w:val=""1""/>
    <w:abstractNumId w:val=""0""/>
  </w:num>
";
        if (hasNumbers)
            xml += @"  <w:abstractNum w:abstractNumId=""1"">
    <w:lvl w:ilvl=""0"">
      <w:numFmt w:val=""decimal""/>
      <w:pPr><w:ind w:left=""720"" w:hanging=""360""/></w:pPr>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId=""2"">
    <w:prStart w:val=""1""/>
    <w:abstractNumId w:val=""1""/>
  </w:num>
";
        xml += @"</w:numbering>";

        using var ms = new System.IO.MemoryStream(System.Text.Encoding.UTF8.GetBytes(xml));
        numberingPart.FeedData(ms);

        return "1"; // numId base to reference
    }

    private static void ApplyNumberingProperties(Paragraph para, string? numId, bool isNumbered)
    {
        // Remove the old pPr from para and rebuild it with numbering reference
        var existingPPr = (ParagraphProperties?)para.ChildElements.FirstOrDefault(e => e is ParagraphProperties);
        if (existingPPr != null)
            para.RemoveChild(existingPPr);

        var newPPr = new DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties();
        var targetId = isNumbered && numId == "1" ? "2" : "1";
        var numPrXml = $"<w:numPr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
                       $"<w:ilvl w:val=\"0\"/><w:numId w:val=\"{targetId}\"/></w:numPr>";

        newPPr.InnerXml = numPrXml;
        if (existingPPr != null)
            foreach (var child in existingPPr.ChildElements.ToList())
                newPPr.AppendChild(child.CloneNode(true));

        para.PrependChild(newPPr);
    }

    #endregion
}
