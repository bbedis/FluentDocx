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
        var model = doc.Model;

        // The SDK builds the package into an intermediate stream; the canonical
        // repackaging (E.0) then writes the deterministic bytes to target. The
        // caller owns target — it is written and flushed here, never disposed.
        using var package = new MemoryStream();
        using var wordDoc = WordprocessingDocument.Create(package, WordprocessingDocumentType.Document);
        var mainDocument = wordDoc.AddMainDocumentPart();

        // A deterministic id for the package-level officeDocument relationship
        // (E.0). Its id is not referenced from content, so naming it is safe;
        // the SDK would otherwise generate a random one per save.
        ((OpenXmlPartContainer)wordDoc).ChangeIdOfPart(mainDocument, "rIdDocument");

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
            : BuildHeaderPart(mainDocument, model.HeaderContent, "rIdHeader");
        var footerPart = model.FooterContent is null
            ? null
            : BuildFooterPart(mainDocument, model.FooterContent, "rIdFooter");
        var headerId = headerPart is null ? null : mainDocument.GetIdOfPart(headerPart);
        var footerId = footerPart is null ? null : mainDocument.GetIdOfPart(footerPart);

        // Emit the styles part. A loaded document writes the source's own styles
        // verbatim — its authored styles and its docDefaults (lang, kern,
        // ligatures) intact — so the round trip returns what Word wrote. A created
        // document gets Word's default template styles (docDefaults, Normal,
        // Heading 1–9, Title, …) plus any named styles the model registered, the
        // same way a python-docx document starts from Word's template.
        {
            // A table style *is* a named style — the same registry, no parallel
            // one. A style a table references is therefore written as a table
            // style; a style no table references stays a paragraph style, which
            // is what it has always been.
            var tableStyleNames = model.Elements.OfType<WordTable>()
                .Select(t => t.StyleName)
                .Where(name => !string.IsNullOrEmpty(name))
                .ToHashSet();

            var stylesDoc = new DocumentFormat.OpenXml.Wordprocessing.Styles();
            foreach (var style in model.Styles)
            {
                var styleElement = new DocumentFormat.OpenXml.Wordprocessing.Style()
                {
                    Type = tableStyleNames.Contains(style.Key)
                        ? DocumentFormat.OpenXml.Wordprocessing.StyleValues.Table
                        : DocumentFormat.OpenXml.Wordprocessing.StyleValues.Paragraph,
                    StyleId = style.Key,
                    CustomStyle = true,
                };
                var name = new DocumentFormat.OpenXml.Wordprocessing.Name { Val = style.Key };
                styleElement.Append(name);

                var styleRunProperties = new DocumentFormat.OpenXml.Wordprocessing.StyleRunProperties();
                RunPropertyMapper.AppendRunFormatting(
                    styleRunProperties,
                    new RunFormatting
                    {
                        Bold = style.Value.Bold == true,
                        Italic = style.Value.Italic == true,
                        FontSize = style.Value.FontSize,
                        FontName = style.Value.FontName,
                        Color = style.Value.Color,
                    });

                if (styleRunProperties.ChildElements.Count > 0)
                {
                    styleElement.Append(styleRunProperties);
                }

                stylesDoc.Append(styleElement);
            }

            var stylesPart = mainDocument.AddNewPart<StyleDefinitionsPart>();
            // A deterministic relationship id (E.0), so the same document always
            // names this part the same way.
            mainDocument.ChangeIdOfPart(stylesPart, "rIdStyles");
            if (model.TryGetPreservedPart("word/styles.xml", out var preservedStyles)
                && preservedStyles is { Length: > 0 })
            {
                // A loaded document: the source's own styles part, verbatim. The
                // typed model's styles are lossy reconstructions of styles this part
                // already defines in full, so writing them over it would re-introduce
                // the very drift preservation exists to stop.
                stylesPart.FeedData(new System.IO.MemoryStream(preservedStyles));
            }
            else
            {
                stylesPart.FeedData(new System.IO.MemoryStream(
                    System.Text.Encoding.UTF8.GetBytes(
                        DefaultTemplate.StylesXmlWith(stylesDoc, model.Defaults))));
            }
        }

        // Word's design tokens: the theme the default styles reference (fonts
        // and colours) and the font table. A loaded document writes the source's
        // own; a created document carries the Office theme values a python-docx
        // document inherits from Word's template.
        var themePart = mainDocument.AddNewPart<ThemePart>();
        mainDocument.ChangeIdOfPart(themePart, "rIdTheme");
        if (model.TryGetPreservedPart("word/theme.xml", out var preservedTheme)
            && preservedTheme is { Length: > 0 })
            themePart.FeedData(new System.IO.MemoryStream(preservedTheme));
        else
            themePart.FeedData(new System.IO.MemoryStream(
                System.Text.Encoding.UTF8.GetBytes(DefaultTemplate.ThemeXml)));

        var fontTablePart = mainDocument.AddNewPart<FontTablePart>();
        mainDocument.ChangeIdOfPart(fontTablePart, "rIdFontTable");
        if (model.TryGetPreservedPart("word/fontTable.xml", out var preservedFontTable)
            && preservedFontTable is { Length: > 0 })
            fontTablePart.FeedData(new System.IO.MemoryStream(preservedFontTable));
        else
            fontTablePart.FeedData(new System.IO.MemoryStream(
                System.Text.Encoding.UTF8.GetBytes(DefaultTemplate.FontTableXml)));

        // A loaded document's own settings and web settings, verbatim — the tab
        // stops, compatibility mode, hyphenation zone and the rest the typed model
        // does not carry. A created document states neither, exactly as before.
        if (model.TryGetPreservedPart("word/settings.xml", out var preservedSettings)
            && preservedSettings is { Length: > 0 })
        {
            var settingsPart = mainDocument.AddNewPart<DocumentSettingsPart>();
            mainDocument.ChangeIdOfPart(settingsPart, "rIdSettings");
            settingsPart.FeedData(new System.IO.MemoryStream(preservedSettings));
        }

        if (model.TryGetPreservedPart("word/webSettings.xml", out var preservedWebSettings)
            && preservedWebSettings is { Length: > 0 })
        {
            var webSettingsPart = mainDocument.AddNewPart<WebSettingsPart>();
            mainDocument.ChangeIdOfPart(webSettingsPart, "rIdWebSettings");
            webSettingsPart.FeedData(new System.IO.MemoryStream(preservedWebSettings));
        }

        // Set document metadata.
        var pkgProps = wordDoc.PackageProperties;
        if (!string.IsNullOrEmpty(model.Properties.Author))  pkgProps.Creator = model.Properties.Author;
        if (!string.IsNullOrEmpty(model.Properties.Title))   pkgProps.Title = model.Properties.Title;
        if (!string.IsNullOrEmpty(model.Properties.Subject))  pkgProps.Subject = model.Properties.Subject;
        if (!string.IsNullOrEmpty(model.Properties.Keywords)) pkgProps.Keywords = model.Properties.Keywords;
        if (model.Properties.Created.HasValue)  pkgProps.Created = DateTime.SpecifyKind(model.Properties.Created.Value, DateTimeKind.Utc);
        if (model.Properties.Modified.HasValue) pkgProps.Modified = DateTime.SpecifyKind(model.Properties.Modified.Value, DateTimeKind.Utc);
        if (!string.IsNullOrEmpty(model.Properties.Category))       pkgProps.Category = model.Properties.Category;
        if (!string.IsNullOrEmpty(model.Properties.Comments))       pkgProps.Description = model.Properties.Comments;
        if (!string.IsNullOrEmpty(model.Properties.LastModifiedBy)) pkgProps.LastModifiedBy = model.Properties.LastModifiedBy;
        if (!string.IsNullOrEmpty(model.Properties.Revision))       pkgProps.Revision = model.Properties.Revision;
        if (!string.IsNullOrEmpty(model.Properties.Version))        pkgProps.Version = model.Properties.Version;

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
        // Pure round trip: the source's own numbering.xml travels verbatim when the
        // document has one AND every list item carries the numId it loaded with, so
        // each list points at the definition the source document wrote. A document
        // the user adds a list to breaks the all-NumIds condition — that part falls
        // back to the rebuilt numbering and the item NumIds are ignored, since the
        // rebuilt part defines only numId 1/2 and a stray source id would dangle.
        var listItems = model.Elements.OfType<WordListItem>().ToList();
        var hasPreservedNumbering = model.TryGetPreservedPart(
            "word/numbering.xml", out var preservedNumbering)
            && preservedNumbering is { Length: > 0 };
        var pureRoundTripNumbering = listItems.Count > 0
            && listItems.All(li => li.NumId is not null)
            && hasPreservedNumbering;

        string? numberingNumId = null;
        if (listItems.Count > 0 && !pureRoundTripNumbering)
            numberingNumId = BuildNumberingPart(mainDocument, model);
        else if (pureRoundTripNumbering)
            WritePreservedNumberingPart(mainDocument, preservedNumbering!);

        // Render body elements via the visitor: polymorphic dispatch (OCP). A new element
        // type only needs a new Accept()/Visit() pair — this loop never changes.
        var visitor = new BodyVisitor(
            mainDocument, body, imageDedupMap, numberingNumId, headerId, footerId, model,
            pureRoundTripNumbering);
        foreach (var element in model.Elements)
            element.Accept(visitor, null);

        body.AppendChild(ToSectionProperties(nextPage: false, headerId, footerId, model));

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

            // Neither <w:bg> nor <w:watermark> is a schema element, so there is no typed
            // SDK class to remove — but the old ones are removed by parsing the XML, not
            // by matching text shapes: a Word-authored <w:bg> with its attributes in any
            // order (or without w:color at all) is removed exactly like ours is.
            var wml = System.Xml.Linq.XNamespace.Get("http://schemas.openxmlformats.org/wordprocessingml/2006/main");
            foreach (var sectPr in body.Descendants<SectionProperties>())
            {
                var xml = System.Xml.Linq.XDocument.Parse(sectPr.OuterXml);
                var root = xml.Root!;
                foreach (var old in root.Elements(wml + "bg").ToList())
                    old.Remove();
                foreach (var old in root.Elements(wml + "watermark").ToList())
                    old.Remove();
                root.Add(System.Xml.Linq.XDocument.Parse(bgXml).Root!);
                root.Add(System.Xml.Linq.XDocument.Parse(watermarkXml).Root!);
                sectPr.InnerXml = root.ToString();
            }
        }

        wordDoc.Save();

        // Save() has flushed the package into `package`. Repackage it into
        // canonical bytes on target: fixed entry order, fixed timestamps, fixed
        // compression, and the core-properties part normalised (E.0). The two
        // together are the only place a byte-level guarantee can come from — the
        // SDK owns the zip writer and exposes no timestamp or id control.
        package.Seek(0, System.IO.SeekOrigin.Begin);
        CanonicalPackage.Repackage(package, target);
        target.Flush();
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
        private readonly bool _preservedNumbering;
        private readonly string? _headerId;
        private readonly string? _footerId;
        private readonly DocumentModel _model;

        // Monotonic counter so every bookmark region in the document gets a unique w:id.
        private int _bookmarkIdCounter;

        // Same, for tracked changes awaiting a decision.
        private int _revisionIdCounter;

        // Monotonic counter for hyperlink relationship ids, so the same document
        // always names its links the same way (E.0 — deterministic serialisation).
        private int _hyperlinkIdCounter;

        // Monotonic counter for the per-section chrome parts, so every section that
        // states its own header or footer gets a deterministic, unique id (E.0).
        private int _sectionChromeCounter;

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
            DocumentModel model,
            bool preservedNumbering = false)
        {
            _main = main;
            _body = body;
            _imageDedupMap = imageDedupMap;
            _numberingNumId = numberingNumId;
            _preservedNumbering = preservedNumbering;
            _headerId = headerId;
            _footerId = footerId;
            _model = model;
        }

        public void Visit(WordParagraph paragraph, IRenderTarget? _)
            => _body.AppendChild(ToParagraph(paragraph, _main, NextHyperlinkRelId));

        /// <summary>
        /// The next deterministic hyperlink relationship id (E.0): derived from the
        /// link's position in the document, so two saves of one model name the same
        /// relationship the same way.
        /// </summary>
        private string NextHyperlinkRelId() =>
            "rIdHyperlink"
            + _hyperlinkIdCounter++.ToString(System.Globalization.CultureInfo.InvariantCulture);

        public void Visit(WordTable table, IRenderTarget? _)
            => _body.AppendChild(ToTable(table));

        public void Visit(WordRule rule, IRenderTarget? _)
            => _body.AppendChild(ToRule(rule));

        public void Visit(WordSection section, IRenderTarget? _)
        {
            // A section that states its own chrome gets parts of its own; a section that
            // states none shares the document's — the same id on every break, so the
            // header/footer repeats the way Word's does.
            var headerId = _headerId;
            var footerId = _footerId;

            if (section.HeaderContent is { } header)
            {
                var part = BuildHeaderPart(_main, header, $"rIdHeaderSection{++_sectionChromeCounter}");
                headerId = _main.GetIdOfPart(part);
            }

            if (section.FooterContent is { } footer)
            {
                var part = BuildFooterPart(_main, footer, $"rIdFooterSection{++_sectionChromeCounter}");
                footerId = _main.GetIdOfPart(part);
            }

            _body.AppendChild(ToSectionBreakParagraph(headerId, footerId, _model, section));
        }

        public void Visit(WordImage image, IRenderTarget? _)
        {
            var hash = Convert.ToBase64String(
                System.Security.Cryptography.MD5.Create().ComputeHash(image.Data));
            if (_imageDedupMap.TryGetValue(hash, out var relId))
                _body.AppendChild(BuildImagePlaceholder(relId, image.RotationDeg));
        }

        public void Visit(WordHyperlink hl, IRenderTarget? _)
        {
            var relationshipId = NextHyperlinkRelId();
            _body.AppendChild(BuildHyperlinkElement(_main, hl, relationshipId));
        }

        public void Visit(WordListItem listItem, IRenderTarget? _)
        {
            // Under a pure round trip the item keeps the source document's own shape:
            // the numbering part already states the indent, so writing a synthesized
            // ListParagraph style and a synthesized indent on top changes how Word
            // resolves the paragraph and shifts every page below it.
            var para = BuildListItemParagraph(listItem, _preservedNumbering);

            // Under a pure round trip the item points at the source document's own
            // numId, which the preserved numbering.xml defines. Otherwise the rebuilt
            // numbering maps bullet → numId 1 and numbered → numId 2, and the item's
            // source id (null for a user-added list) is ignored.
            string? numId = null;
            if (_preservedNumbering && listItem.NumId is int src)
                numId = src.ToString(System.Globalization.CultureInfo.InvariantCulture);
            else if (_numberingNumId is not null)
                numId = listItem.IsNumbered && _numberingNumId == "1" ? "2" : "1";

            if (numId is not null)
                ApplyNumberingProperties(para, numId, listItem.IndentLevel);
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

    private static HeaderPart BuildHeaderPart(MainDocumentPart main, WordPageContent content, string relationshipId)
    {
        var part = main.AddNewPart<HeaderPart>();
        // A deterministic relationship id (E.0), so the same document always
        // names this part the same way.
        main.ChangeIdOfPart(part, relationshipId);
        var header = part.Header ??= new Header();
        header.AppendChild(ToPageContentParagraph(content));
        return part;
    }

    private static FooterPart BuildFooterPart(MainDocumentPart main, WordPageContent content, string relationshipId)
    {
        var part = main.AddNewPart<FooterPart>();
        main.ChangeIdOfPart(part, relationshipId);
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
                    paragraph.AppendChild(ToRun(text.Text, new RunFormatting()));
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
    // SectionType = nextPage plus the header/footer references — the section's own
    // chrome when it states any, the document's when it does not.
    private static Paragraph ToSectionBreakParagraph(
        string? headerId, string? footerId, DocumentModel model, WordSection? section = null)
    {
        var properties = new ParagraphProperties();
        properties.AppendChild(ToSectionProperties(nextPage: true, headerId, footerId, model, section));
        var paragraph = new Paragraph();
        paragraph.AppendChild(properties);
        return paragraph;
    }

    // Builds a w:sectPr referencing the header/footer parts the caller resolved and,
    // when nextPage, marks a new-section-on-new-page break. The geometry is the section's
    // when it states any, side by side, else the document's — a document that mixes
    // portrait and landscape sections writes each break its own w:pgSz/w:pgMar.
    private static SectionProperties ToSectionProperties(
        bool nextPage, string? headerId, string? footerId, DocumentModel model,
        WordSection? section = null)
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

        // Page size — the section's stated geometry wins when it has one, side by
        // side, else the model's (v7 Phase G: a loaded document round-trips its
        // w:pgSz/w:pgMar); otherwise the default: 8.5x11in, oriented by the section's
        // own statement when it has one and by the model's when it has not.
        // A section that states both sizes is oriented by them — w > h is landscape,
        // the way Word reads it. w:pgSz follows the references and the section type
        // in CT_SectPr, so it is appended last — with w:pgMar after it.
        var width = section?.PageWidthPt ?? model.PageWidthPt;
        var height = section?.PageHeightPt ?? model.PageHeightPt;
        var landscape = section?.Orientation is WordPageOrientation stated
            ? stated == WordPageOrientation.Landscape
            : section is { PageWidthPt: double statedWidth, PageHeightPt: double statedHeight }
                ? statedWidth > statedHeight
                : model.PageOrientation == WordPageOrientation.Landscape;

        // An orientation the section states outranks a size it inherited: a page whose
        // width and height contradict w:orient is a page Word may redraw, so a stated
        // size turns to match. An unstated side stays unstated — the fallbacks below
        // answer for it, already oriented by the same statement.
        if (section?.Orientation is { } statedOrientation
            && width is double statedWidthPt
            && height is double statedHeightPt
            && (statedWidthPt > statedHeightPt) != (statedOrientation == WordPageOrientation.Landscape))
        {
            (width, height) = (statedHeightPt, statedWidthPt);
        }

        sectionProperties.AppendChild(new PageSize
        {
            Width = (uint)((width ?? (landscape ? 792 : 612)) * 20),
            Height = (uint)((height ?? (landscape ? 612 : 792)) * 20),
            Orient = landscape ? PageOrientationValues.Landscape : null,
        });

        // Page margins — the section's stated sides win, side by side, else the
        // model's; an unstated side falls back to the defaults Word's own template
        // carries (1" top/bottom, 1.25" left/right, 0.5" header/footer, twips), so a
        // viewer never has to guess. "Unset" is not "zero" (the D2 lesson) — hence
        // the fallbacks, not zeros. CT_SectPr order after w:pgSz: w:pgMar, then
        // w:cols, then — much later — w:docGrid.
        sectionProperties.AppendChild(new PageMargin
        {
            // The SDK types these sides inconsistently — Top/Bottom are Int32Value,
            // Left/Right UInt32Value — so each side casts to its own.
            Top = (int)((section?.MarginTopPt ?? model.MarginTopPt ?? 72) * 20),
            Bottom = (int)((section?.MarginBottomPt ?? model.MarginBottomPt ?? 72) * 20),
            Left = (uint)((section?.MarginLeftPt ?? model.MarginLeftPt ?? 90) * 20),
            Right = (uint)((section?.MarginRightPt ?? model.MarginRightPt ?? 90) * 20),
            Header = (uint)((section?.HeaderDistancePt ?? model.HeaderDistancePt ?? 36) * 20),
            Footer = (uint)((section?.FooterDistancePt ?? model.FooterDistancePt ?? 36) * 20),
            Gutter = 0,
        });
        // w:cols/@w:space — the default tab stop, in twips. The section's stated distance
        // wins, else the document-global one, else Word's half inch. This used to be the
        // constant "720" whatever the source stated: on a document whose own tab stop is
        // 708 every implicit tab moved 12 twips, and a tabbed line inside its wrap
        // threshold could cross it — reflowing the section and repaginating below it.
        // w:space is exposed as StringValue by the SDK 3.x schema binding, and the
        // twips are rounded and written invariantly: a culture that decimal-separates
        // with a comma would otherwise emit a value the schema rejects.
        var tabStopTwips = (long)Math.Round(
            (section?.TabStopDistancePt ?? model.TabStopDistancePt ?? 36) * 20);
        sectionProperties.AppendChild(new Columns
        {
            Space = tabStopTwips.ToString(System.Globalization.CultureInfo.InvariantCulture),
        });
        // w:docGrid/@w:linePitch — the grid a snap-to-grid paragraph lays out on, in
        // twips. The section's stated pitch wins, else the document-global one, else
        // Word's own 18 pt (360 twips). A writer that states its own constant instead
        // of the source's overrides the grid the source laid out on.
        var linePitchTwips = (int)Math.Round(
            (section?.DocGridLinePitchPt ?? model.DocGridLinePitchPt ?? 18) * 20);
        sectionProperties.AppendChild(new DocGrid { LinePitch = linePitchTwips });

        return sectionProperties;
    }

    private static Paragraph ToParagraph(WordParagraph p, MainDocumentPart main, Func<string> nextHyperlinkRelId)
    {
        var paragraph = new Paragraph();
        var pPr = new ParagraphProperties();

        // Style → w:pStyle. CT_PPr allows exactly one, so a named style stands in for the
        // one a heading level implies rather than being appended beside it: both are style
        // names, and the caller's is the more specific of the two. Emitting both produced
        // a paragraph the schema rejects.
        var styleId = !string.IsNullOrEmpty(p.StyleName)
            ? p.StyleName
            : p.HeadingLevel is int level ? $"Heading{level}"
            : null;

        if (styleId is not null)
            pPr.AppendChild(new ParagraphStyleId { Val = styleId });

        AppendParagraphProperties(pPr, p);
        paragraph.AppendChild(pPr);

        // Walk runs — at least one always exists (degenerate single-run).
        //
        // The paragraph is the baseline for its runs and a run refines whatever it states.
        // This used to branch on `p.Runs.Any(r => !string.IsNullOrEmpty(r.Text))`, which is
        // true for any paragraph constructed with text — so a paragraph built as
        // `new WordParagraph("…") { Bold = true, FontSize = 28 }` took the run-level path and
        // lost all of its formatting. WordRun.Bold/Italic are nullable now, so "the run did
        // not say" is a distinct value and no guessing is needed.
        foreach (var run in p.Runs)
        {
            var rPr = new RunProperties();
            RunPropertyMapper.AppendRunFormatting(rPr, RunPropertyMapper.Resolve(run, p));

            var runElement = new Run();
            if (rPr.ChildElements.Count > 0) runElement.AppendChild(rPr);
            AppendRunText(runElement, run.Text ?? string.Empty);

            // A run that states a URL is a link: Word writes it as a w:hyperlink
            // around the run, the target as an external relationship — the shape a
            // loaded document's inline links came in as, so the round-trip keeps
            // the link inside its paragraph instead of detaching it.
            if (run.HyperlinkUrl is string url)
            {
                var relId = nextHyperlinkRelId();

                // The SDK refuses hyperlink-type relationships through
                // AddExternalRelationship — AddHyperlinkRelationship is the door,
                // and it takes the id, so the relationship stays deterministic (E.0).
                main.AddHyperlinkRelationship(new System.Uri(url), isExternal: true, relId);

                var hyperlink = new Hyperlink { Id = relId };
                hyperlink.AppendChild(runElement);
                paragraph.AppendChild(hyperlink);
            }
            else
                paragraph.AppendChild(runElement);
        }

        return paragraph;
    }

    /// <summary>Points to the twips string OOXML's length attributes carry.</summary>
    private static string Twips(double points) => ((int)Math.Round(points * 20)).ToString();

    /// <summary>
    /// Appends the paragraph's layout properties to <paramref name="pPr"/> in the
    /// order <c>CT_PPr</c> requires: <c>w:keepNext</c>, <c>w:keepLines</c>,
    /// <c>w:pageBreakBefore</c>, <c>w:widowControl</c>, <c>w:tabs</c>,
    /// <c>w:spacing</c>, <c>w:ind</c>, <c>w:jc</c>.
    /// </summary>
    /// <remarks>
    /// One place owns the sequence, and both the body's and a cell's paragraph
    /// path go through it — a property added here reaches both outputs without
    /// either call site knowing, and the order cannot drift between them.
    /// </remarks>
    private static void AppendParagraphProperties(ParagraphProperties pPr, WordParagraph p)
    {
        if (p.KeepWithNext)
            pPr.AppendChild(new KeepNext());

        if (p.KeepLines)
            pPr.AppendChild(new KeepLines());

        // CT_PPrBase places pageBreakBefore between keepLines and widowControl.
        if (p.PageBreakBefore)
            pPr.AppendChild(new PageBreakBefore());

        if (p.WidowControl)
            pPr.AppendChild(new WidowControl());

        // The lines the paragraph draws around itself (w:pBdr). CT_PPr is a sequence, so
        // pBdr lands after widowControl and before tabs — a document that separates its
        // sections with a bottom border on an empty paragraph keeps the divider here.
        if (p.BorderSides.Count > 0)
            pPr.AppendChild(ToParagraphBorders(p.BorderSides));

        if (p.TabStops.Count > 0)
        {
            var tabs = new Tabs();
            foreach (var stop in p.TabStops)
            {
                var tab = new TabStop
                {
                    Val = ToTabStopValue(stop.Alignment),
                    Position = (int)Math.Round(stop.Position * 20),
                };

                // A leader the stop did not state is left out — spaces only.
                if (stop.Leader is WordTabLeader leader)
                    tab.Leader = ToTabLeader(leader);

                tabs.AppendChild(tab);
            }

            pPr.AppendChild(tabs);
        }

        // Spacing → w:spacing (before/after in twips; line in 240ths of a line
        // under the auto rule, in twips under exact/atLeast). One element carries
        // them all — CT_PPr allows one.
        if (p.SpacingBefore is double || p.SpacingAfter is double
            || p.LineSpacing is double || p.LineSpacingRule is WordLineSpacingRule.Single)
        {
            var spacing = new SpacingBetweenLines();
            if (p.SpacingBefore is double before) spacing.Before = Twips(before);
            if (p.SpacingAfter is double after)   spacing.After  = Twips(after);

            // The line is emitted only when the caller stated a line value, or
            // stated the Single rule — which needs no value. The rule changes the
            // unit of LineSpacing: a multiple under auto, a height in points under
            // exact/atLeast. No rule stated keeps the multiple reading D3.2 shipped.
            if (p.LineSpacing is double || p.LineSpacingRule == WordLineSpacingRule.Single)
            {
                var rule = p.LineSpacingRule ?? WordLineSpacingRule.Multiple;
                spacing.Line = rule switch
                {
                    WordLineSpacingRule.Single => "240",
                    WordLineSpacingRule.Exactly => Twips(p.LineSpacing ?? 0),
                    WordLineSpacingRule.AtLeast => Twips(p.LineSpacing ?? 0),
                    _ => ((int)Math.Round((p.LineSpacing ?? 1) * 240)).ToString(),
                };
                spacing.LineRule = rule switch
                {
                    WordLineSpacingRule.Exactly => LineSpacingRuleValues.Exact,
                    WordLineSpacingRule.AtLeast => LineSpacingRuleValues.AtLeast,
                    _ => LineSpacingRuleValues.Auto,
                };
            }

            pPr.AppendChild(spacing);
        }

        if (BuildIndentation(p.LeftIndent, p.RightIndent, p.FirstLineIndent, p.HangingIndent) is { } indentation)
            pPr.AppendChild(indentation);

        // Alignment → w:jc.
        if (p.Alignment is WordAlignment alignment && alignment != WordAlignment.Left)
            pPr.AppendChild(new Justification { Val = ToJustification(alignment) });

        // The paragraph mark's own properties → w:pPr/w:rPr: the face a blank line or
        // a break's mark line stands at. CT_PPr places rPr after jc.
        // All four script slots, not just w:ascii. The paragraph mark is the pilcrow — a
        // high-ANSI character — so with only the ascii slot set the mark falls back to
        // the document default face on every blank line and every break's mark line,
        // which is a different line height and repaginates the document. Runs already
        // write all four.
        if (p.MarkFontName is not null || p.MarkFontSizePt is not null
            || p.MarkFontSizeCs is not null || !string.IsNullOrEmpty(p.MarkLanguage)
            || p.MarkBold is not null || p.MarkItalic is not null
            || p.MarkColor is not null || p.MarkUnderline is not null
            || p.MarkBoldComplexScript is not null || p.MarkItalicComplexScript is not null)
        {
            // The mark's block is a CT_RPr like any run's, so it is written by the one
            // writer that already knows the schema's order rather than by a second
            // hand-rolled list that has to be extended every time a property joins.
            var mark = new ParagraphMarkRunProperties();
            RunPropertyMapper.AppendRunFormatting(mark, new RunFormatting
            {
                FontName = p.MarkFontName,
                FontSize = p.MarkFontSizePt,
                FontSizeCs = p.MarkFontSizeCs,
                Language = p.MarkLanguage,
                Bold = p.MarkBold is true,
                Italic = p.MarkItalic is true,
                Color = p.MarkColor,
                UnderlineStyle = p.MarkUnderline,
                BoldCs = p.MarkBoldComplexScript is true,
                ItalicCs = p.MarkItalicComplexScript is true,
            });
            pPr.AppendChild(mark);
        }
    }

    /// <summary>
    /// Builds <c>w:ind</c> from the model's indentation in points, or
    /// <see langword="null"/> when the paragraph states none. A first-line and a
    /// hanging indent are counterparts — the model clears one when the other is
    /// set, so at most one is ever emitted. Left and right are independent.
    /// </summary>
    private static Indentation? BuildIndentation(double? left, double? right, double? firstLine, double? hanging)
    {
        if (left is null && right is null && firstLine is null && hanging is null)
            return null;

        var indentation = new Indentation();
        if (left is double l)           indentation.Left     = Twips(l);
        if (right is double r)          indentation.Right    = Twips(r);
        if (firstLine is double first)  indentation.FirstLine = Twips(first);
        else if (hanging is double h)   indentation.Hanging   = Twips(h);
        return indentation;
    }

    /// <summary>Maps the model's tab alignment onto <c>w:tab</c>'s enumeration.</summary>
    private static TabStopValues ToTabStopValue(WordTabAlignment alignment) => alignment switch
    {
        WordTabAlignment.Left => TabStopValues.Left,
        WordTabAlignment.Center => TabStopValues.Center,
        WordTabAlignment.Right => TabStopValues.Right,
        WordTabAlignment.Decimal => TabStopValues.Decimal,
        WordTabAlignment.Bar => TabStopValues.Bar,
        _ => TabStopValues.Left,
    };

    /// <summary>Maps the model's tab leader onto <c>w:tab</c>'s leader enumeration.</summary>
    private static TabStopLeaderCharValues ToTabLeader(WordTabLeader leader) => leader switch
    {
        WordTabLeader.None => TabStopLeaderCharValues.None,
        WordTabLeader.Dot => TabStopLeaderCharValues.Dot,
        WordTabLeader.Heavy => TabStopLeaderCharValues.Heavy,
        WordTabLeader.Hyphen => TabStopLeaderCharValues.Hyphen,
        WordTabLeader.MiddleDot => TabStopLeaderCharValues.MiddleDot,
        WordTabLeader.Underscore => TabStopLeaderCharValues.Underscore,
        _ => TabStopLeaderCharValues.None,
    };

    /// <summary>Maps the model's table alignment onto <c>w:jc</c>'s enumeration.</summary>
    private static TableRowAlignmentValues ToTableAlignment(WordTableAlignment alignment) => alignment switch
    {
        WordTableAlignment.Left => TableRowAlignmentValues.Left,
        WordTableAlignment.Center => TableRowAlignmentValues.Center,
        WordTableAlignment.Right => TableRowAlignmentValues.Right,
        _ => TableRowAlignmentValues.Left,
    };

    /// <summary>
    /// Appends a run's text, splitting on <c>'\t'</c> and <c>'\n'</c>: each tab becomes
    /// a <c>w:tab</c> between the text segments, which is what advances to the next
    /// tab stop, and each newline a <c>w:br</c> — the manual line break Word shows.
    /// </summary>
    private static void AppendRunText(OpenXmlCompositeElement run, string text)
    {
        var source = text ?? string.Empty;
        var start = 0;
        for (var i = 0; i <= source.Length; i++)
        {
            if (i < source.Length && source[i] is not ('\t' or '\n'))
                continue;

            var segment = source.Substring(start, i - start);

            // xml:space="preserve" only where the segment carries edge whitespace. Marking
            // every w:t is not neutral: a segment the source left un-preserved had its
            // leading and trailing spaces stripped by Word, and preserving them here puts
            // a space on the page the source never showed — on a line that then wraps
            // somewhere else, and every line below it moves with it.
            run.AppendChild(new Text(segment)
            {
                Space = segment.Length > 0 &&
                        (char.IsWhiteSpace(segment[0]) || char.IsWhiteSpace(segment[^1]))
                    ? SpaceProcessingModeValues.Preserve
                    : null,
            });
            if (i < source.Length)
            {
                OpenXmlElement separator = source[i] == '\t' ? new TabChar() : new Break();
                run.AppendChild(separator);
            }

            start = i + 1;
        }
    }

    private static Run ToRun(string text, RunFormatting formatting)
    {
        var props = new RunProperties();
        RunPropertyMapper.AppendRunFormatting(props, formatting);

        var run = new Run();
        if (props.ChildElements.Count > 0)
        {
            run.AppendChild(props);
        }

        AppendRunText(run, text);
        return run;
    }

    /// <summary>The size a rule's paragraph mark is drawn at, in points.</summary>
    private const double RuleMarkPoints = 1;

    /// <summary>
    /// Maps the model's border style onto the OOXML one. A side with no line is
    /// <c>nil</c> — the value ECMA-376 uses for "no border" — rather than omitted, because
    /// an omitted side inherits from the table style instead.
    /// </summary>
    private static BorderValues ToBorderValues(WordBorder style) => style switch
    {
        WordBorder.Single => BorderValues.Single,
        WordBorder.Double => BorderValues.Double,
        WordBorder.Dashed => BorderValues.DashSmallGap,
        WordBorder.Dotted => BorderValues.DotDash,
        WordBorder.Thick => BorderValues.Thick,
        _ => BorderValues.Nil,
    };

    /// <summary>
    /// The line weight a border is drawn at, in eighths of a point. A side with no line is
    /// zero-weight; <see cref="WordBorder.Thick"/> is drawn heavier than the rest, which is
    /// what "thick" asks for.
    /// </summary>
    private static uint BorderEighths(WordBorder style) => style switch
    {
        WordBorder.None => 0,
        WordBorder.Thick => 12,
        _ => 4,
    };

    /// <summary>
    /// Builds one side's border element. A side with no line comes out as <c>nil</c> rather
    /// than absent — an absent side inherits from the table or cell style, which is not the
    /// same answer.
    /// </summary>
    private static T ToBorderElement<T>(SideBorder border)
        where T : BorderType, new()
        => new T
        {
            Val = ToBorderValues(border.Style),
            Size = border.WidthPt is double w
                ? (uint)Math.Round(w * 8)
                : BorderEighths(border.Style),
            Space = border.SpacePt is double s ? (uint)Math.Round(s) : null,
            Color = border.Color?.Hex ?? "000000",
        };

    /// <summary>Builds one side of a table's borders.</summary>
    private static T ToSideBorder<T>(WordTable table, WordBorderSide side)
        where T : BorderType, new()
        => ToBorderElement<T>(table.BorderSides.TryGetValue(side, out var border) ? border : default);

    /// <summary>
    /// The cell's <c>w:tcBorders</c>, resolved side by side, or <see langword="null"/> when
    /// no side of it carries a line.
    /// </summary>
    /// <remarks>
    /// <c>CT_TcBorders</c> is a sequence: top, left, bottom, right.
    /// </remarks>
    private static TableCellBorders? ToCellBorders(WordCell cell)
    {
        (WordBorderSide Side, SideBorder Border)[] sides =
        [
            (WordBorderSide.Top, cell.ResolveBorder(WordBorderSide.Top)),
            (WordBorderSide.Left, cell.ResolveBorder(WordBorderSide.Left)),
            (WordBorderSide.Bottom, cell.ResolveBorder(WordBorderSide.Bottom)),
            (WordBorderSide.Right, cell.ResolveBorder(WordBorderSide.Right)),
        ];

        if (sides.All(entry => entry.Border.Style == WordBorder.None))
            return null;

        var borders = new TableCellBorders();
        borders.TopBorder = ToBorderElement<TopBorder>(sides[0].Border);
        borders.LeftBorder = ToBorderElement<LeftBorder>(sides[1].Border);
        borders.BottomBorder = ToBorderElement<BottomBorder>(sides[2].Border);
        borders.RightBorder = ToBorderElement<RightBorder>(sides[3].Border);

        return borders;
    }

    /// <summary>
    /// The paragraph's <c>w:pBdr</c>, resolved side by side. CT_ParaBr is a sequence too —
    /// top, left, bottom, right, between, bar — so the sides are appended in that order
    /// rather than in the order the map happens to hold them.
    /// </summary>
    /// <param name="sides">The sides the paragraph states.</param>
    /// <returns>The border element, carrying one child per stated side.</returns>
    private static ParagraphBorders ToParagraphBorders(IDictionary<WordBorderSide, SideBorder> sides)
    {
        var borders = new ParagraphBorders();

        if (sides.TryGetValue(WordBorderSide.Top, out var top))
            borders.TopBorder = ToBorderElement<TopBorder>(top);
        if (sides.TryGetValue(WordBorderSide.Left, out var left))
            borders.LeftBorder = ToBorderElement<LeftBorder>(left);
        if (sides.TryGetValue(WordBorderSide.Bottom, out var bottom))
            borders.BottomBorder = ToBorderElement<BottomBorder>(bottom);
        if (sides.TryGetValue(WordBorderSide.Right, out var right))
            borders.RightBorder = ToBorderElement<RightBorder>(right);

        return borders;
    }

    /// <summary>Maps the model's vertical alignment onto <c>w:vAlign</c>.</summary>
    private static TableVerticalAlignmentValues ToVerticalAlignment(WordVerticalAlignment alignment) => alignment switch
    {
        WordVerticalAlignment.Top => TableVerticalAlignmentValues.Top,
        WordVerticalAlignment.Center => TableVerticalAlignmentValues.Center,
        _ => TableVerticalAlignmentValues.Bottom,
    };

    /// <summary>
    /// The cell's <c>w:tcPr</c>, or <see langword="null"/> when it carries none of the four.
    /// </summary>
    /// <remarks>
    /// <para>
    /// A cell carries exactly one <c>w:tcPr</c>, whose children follow <c>CT_TcPr</c>'s
    /// sequence: <c>w:gridSpan</c>, <c>w:tcBorders</c>, <c>w:shd</c>, <c>w:vAlign</c>. It
    /// used to prepend up to three separate ones — one for the span and the alignment, one
    /// for the shading and one for the borders — so a cell carrying all three was a document
    /// the schema rejects.
    /// </para>
    /// <para>
    /// A border is resolved per side. A side the cell named wins, a side it did not falls
    /// back to <see cref="WordCell.CellBorder"/>, and a side neither named is <c>nil</c> —
    /// an absent side would inherit from the table style instead.
    /// </para>
    /// </remarks>
    private static TableCellProperties? ToCellProperties(WordCell cell)
    {
        var borders = ToCellBorders(cell);

        if (cell.ColSpan <= 1 && cell.RowSpan <= 1 && borders is null
            && cell.ShadeColor is null && !cell.VerticalAlignment.HasValue
            && cell.Width is null && cell.CellMargins is null)
            return null;

        var properties = new TableCellProperties();

        // CT_TcPr is a sequence: tcW, then gridSpan, then vMerge, then tcBorders,
        // then shd, then vAlign. A restart carries the value; a continuation
        // (emitted by BuildMergeContinuation) carries none, which OOXML reads as
        // "continue".
        if (cell.Width is double width)
            properties.AppendChild(new TableCellWidth { Width = Twips(width), Type = TableWidthUnitValues.Dxa });

        if (cell.ColSpan > 1)
            properties.AppendChild(new GridSpan { Val = cell.ColSpan });

        if (cell.RowSpan > 1)
            properties.AppendChild(new VerticalMerge { Val = MergedCellValues.Restart });

        if (borders is not null)
            properties.AppendChild(borders);

        if (cell.ShadeColor is WordColor shade)
            properties.AppendChild(new Shading { Val = ShadingPatternValues.Clear, Fill = shade.Hex });

        // The cell's own padding. CT_TcPr places w:tcMar after w:shd and before w:vAlign.
        // A cell that states none keeps the table's w:tblCellMar, so writing one here only
        // where the cell said something is what keeps the two apart.
        if (BuildCellMarginsForCell(cell.CellMargins) is { } cellMar)
            properties.AppendChild(cellMar);

        if (cell.VerticalAlignment.HasValue)
            properties.AppendChild(new TableCellVerticalAlignment
            {
                Val = ToVerticalAlignment(cell.VerticalAlignment.Value),
            });

        return properties;
    }

    /// <summary>
    /// Builds the paragraph that carries a rule.
    /// </summary>
    /// <remarks>
    /// <para>
    /// A rule is a bottom border on a paragraph (§17.3.1.9 — <c>w:pBdr</c>), not a table
    /// with one side drawn. The paragraph mark is sized down so that the line lands where
    /// the caller put it: at the default size the rule would arrive a whole empty line
    /// below the content above it, which is not what a divider is for.
    /// </para>
    /// <para>
    /// <c>CT_PPr</c> is a sequence, so the order these are appended in matters —
    /// <c>w:pBdr</c> comes long before <c>w:rPr</c>.
    /// </para>
    /// </remarks>
    private static Paragraph ToRule(WordRule rule)
    {
        var bottom = new BottomBorder
        {
            Val = BorderValues.Single,
            Size = (uint)Math.Max(1, Math.Round(rule.Weight * 8)),
            Space = 1,
            Color = rule.Color?.Hex ?? "000000",
        };

        var borders = new ParagraphBorders();
        borders.BottomBorder = bottom;

        // ParagraphMarkRunProperties IS the w:rPr — its children are the run properties
        // themselves. Wrapping them in a RunProperties nested a second w:rPr inside it,
        // which the schema rejects.
        var mark = new ParagraphMarkRunProperties();
        mark.AppendChild(new FontSize { Val = RunPropertyMapper.FontSizeHalfPoints(RuleMarkPoints) });

        var properties = new ParagraphProperties();
        properties.AppendChild(borders);
        properties.AppendChild(mark);

        return new Paragraph(properties);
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
        // Emitted only where the caller named at least one side. A table that names
        // none says nothing about its borders and inherits them from the table style —
        // writing an all-nil block on top of that is an answer the caller never gave,
        // and it erases the borders the style would have drawn. Once a side is named
        // the other three are emitted too, because an omitted side inherits from the
        // table style and a caller who named three would otherwise get a line on the
        // fourth. The inside lines are emitted only where the caller named them,
        // because "no inside line" and "an inside line the table style supplies" are
        // different answers and only the caller knows which one it meant.
        TableBorders? tblBorders = null;
        if (table.BorderSides.Count > 0)
        {
            tblBorders = new TableBorders
            {
                TopBorder = ToSideBorder<TopBorder>(table, WordBorderSide.Top),
                LeftBorder = ToSideBorder<LeftBorder>(table, WordBorderSide.Left),
                BottomBorder = ToSideBorder<BottomBorder>(table, WordBorderSide.Bottom),
                RightBorder = ToSideBorder<RightBorder>(table, WordBorderSide.Right),
            };

            if (table.BorderSides.ContainsKey(WordBorderSide.InsideHorizontal))
            {
                tblBorders.InsideHorizontalBorder =
                    ToSideBorder<InsideHorizontalBorder>(table, WordBorderSide.InsideHorizontal);
            }

            if (table.BorderSides.ContainsKey(WordBorderSide.InsideVertical))
            {
                tblBorders.InsideVerticalBorder =
                    ToSideBorder<InsideVerticalBorder>(table, WordBorderSide.InsideVertical);
            }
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
        // appended first, which is a schema violation. Inside the tblPr, CT_TblPr
        // is a sequence too: tblStyle, then jc, then tblBorders, then tblLayout,
        // then tblCellMar.
        var tblProps = new DocumentFormat.OpenXml.Wordprocessing.TableProperties();
        if (!string.IsNullOrEmpty(table.StyleName))
            tblProps.AppendChild(new TableStyle { Val = table.StyleName });
        if (table.Alignment is WordTableAlignment alignment)
            tblProps.AppendChild(new TableJustification { Val = ToTableAlignment(alignment) });

        // The table's push off the left margin. CT_TblPr places w:tblInd after w:jc and
        // before w:tblBorders; without it a table the source indented comes back on the
        // margin and every line under it reflows.
        if (table.Indentation is double indent)
            tblProps.AppendChild(new TableIndentation
            {
                Type = TableWidthUnitValues.Dxa,
                Width = (int)Math.Round(indent * 20),
            });

        if (tblBorders is not null)
            tblProps.AppendChild(tblBorders);
        if (table.Autofit is bool autofit)
            tblProps.AppendChild(new TableLayout { Type = autofit ? TableLayoutValues.Autofit : TableLayoutValues.Fixed });
        if (BuildCellMargins(table.CellMargins) is { } cellMar)
            tblProps.AppendChild(cellMar);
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

        // Vertical merges in flight: grid column → how many further rows it must
        // be continued into. A cell states where a merge starts and how far it
        // reaches; the serializer places the continuations, because a ragged row
        // below the anchor needs one inserted at the merged column rather than
        // its own content shifted.
        var pendingMerges = new Dictionary<int, int>();

        foreach (var row in table.Rows)
        {
            var ooxmlRow = new TableRow();

            var isFirstRow = hasHeader && row == table.Rows.First();
            if (isFirstRow)
                hasHeader = false;

            // CT_TrPr is a sequence: trHeight precedes tblHeader, and one w:trPr
            // carries both — a row with a height and a repeat header.
            if (row.RowHeight is double || isFirstRow)
            {
                var rowProps = new DocumentFormat.OpenXml.Wordprocessing.TableRowProperties();
                if (row.RowHeight is double height)
                {
                    // A minimum, not a fixed height: the row grows with its content.
                    rowProps.AppendChild(new TableRowHeight
                    {
                        Val = (uint)Math.Round(height * 20),
                        HeightType = HeightRuleValues.AtLeast,
                    });
                }

                if (isFirstRow)
                    rowProps.AppendChild(new TableHeader()); // presence alone = repeat header in OOXML

                ooxmlRow.PrependChild(rowProps);
            }

            // Place this row's cells, skipping the columns a merge from above
            // covers: those get continuation cells, and the row's own content
            // flows into the columns the merge does not cover.
            var column = 0;
            var cellIndex = 0;
            while (cellIndex < row.Cells.Count || column < maxColumns)
            {
                if (pendingMerges.TryGetValue(column, out var remaining))
                {
                    ooxmlRow.AppendChild(BuildMergeContinuation());
                    if (--remaining <= 0)
                        pendingMerges.Remove(column);
                    column++;
                }
                else if (cellIndex < row.Cells.Count)
                {
                    var cell = row.Cells[cellIndex++];
                    var span = Math.Max(1, cell.ColSpan);
                    ooxmlRow.AppendChild(ToCell(cell, maxColumns));

                    if (cell.RowSpan > 1)
                    {
                        for (var c = column; c < column + span; c++)
                            pendingMerges[c] = cell.RowSpan - 1;
                    }

                    column += span;
                }
                else
                {
                    // Pad a short row up to the grid.
                    ooxmlRow.AppendChild(ToCell(new WordCell(string.Empty), 0));
                    column++;
                }
            }

            ooxmlTable.AppendChild(ooxmlRow);
        }

        return ooxmlTable;
    }

    /// <summary>
    /// A cell that continues a vertical merge from the row above: an empty cell
    /// whose one property is a <c>w:vMerge</c> with no value — the value OOXML
    /// reads as "continue". Word ignores a continuation's content; the empty
    /// paragraph keeps the cell well-formed, as Word's own files carry it.
    /// </summary>
    private static TableCell BuildMergeContinuation()
        => new(
            new TableCellProperties(new VerticalMerge()),
            new Paragraph(new Run(new Text(string.Empty))));

    /// <summary>
    /// The table's <c>w:tblCellMar</c>, or <see langword="null"/> when no side
    /// is stated. A side not stated is not written — the style or the reader's
    /// default answers for it, and "unset" is not "zero". The SDK's typed
    /// setters place the sides in schema order regardless of assignment order.
    /// </summary>
    private static TableCellMarginDefault? BuildCellMargins(WordCellMargins? margins)
    {
        if (margins is null
            || (margins.Top is null && margins.Bottom is null
                && margins.Left is null && margins.Right is null))
            return null;

        var cellMar = new TableCellMarginDefault();
        if (margins.Top is double top)
            cellMar.TopMargin = new TopMargin { Width = Twips(top), Type = TableWidthUnitValues.Dxa };
        if (margins.Left is double left)
            cellMar.TableCellLeftMargin = new TableCellLeftMargin { Width = (short)Math.Round(left * 20), Type = TableWidthValues.Dxa };
        if (margins.Bottom is double bottom)
            cellMar.BottomMargin = new BottomMargin { Width = Twips(bottom), Type = TableWidthUnitValues.Dxa };
        if (margins.Right is double right)
            cellMar.TableCellRightMargin = new TableCellRightMargin { Width = (short)Math.Round(right * 20), Type = TableWidthValues.Dxa };

        return cellMar;
    }

    /// <summary>
    /// The cell's own <c>w:tcMar</c>, or <see langword="null"/> when the cell states no
    /// padding. A separate builder from <see cref="BuildCellMargins"/> because the two
    /// elements are different SDK types — <c>w:tblCellMar</c> is
    /// <c>TableCellMarginDefault</c> with <c>TableCellLeftMargin</c>/<c>TableCellRightMargin</c>
    /// children, while <c>w:tcMar</c> is <c>TableCellMargin</c> with plain
    /// <c>LeftMargin</c>/<c>RightMargin</c> — and writing the table's type inside a cell's
    /// properties is a document the schema rejects.
    /// </summary>
    private static TableCellMargin? BuildCellMarginsForCell(WordCellMargins? margins)
    {
        if (margins is null
            || (margins.Top is null && margins.Bottom is null
                && margins.Left is null && margins.Right is null))
            return null;

        var cellMar = new TableCellMargin();
        if (margins.Top is double top)
            cellMar.TopMargin = new TopMargin { Width = Twips(top), Type = TableWidthUnitValues.Dxa };
        if (margins.Left is double left)
            cellMar.LeftMargin = new LeftMargin { Width = Twips(left), Type = TableWidthUnitValues.Dxa };
        if (margins.Bottom is double bottom)
            cellMar.BottomMargin = new BottomMargin { Width = Twips(bottom), Type = TableWidthUnitValues.Dxa };
        if (margins.Right is double right)
            cellMar.RightMargin = new RightMargin { Width = Twips(right), Type = TableWidthUnitValues.Dxa };

        return cellMar;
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
            paragraph.AppendChild(ToRun(cell.Text, new RunFormatting
            {
                Bold = cell.Bold,
                Color = needsParaColor ? cell.Color : null,
            }));
            tableCell.AppendChild(paragraph);
        }

        // Shading, borders, the span and the alignment all live on the cell's one w:tcPr —
        // prepending a separate one for each produced a cell the schema rejects.
        if (ToCellProperties(cell) is { } properties)
            tableCell.PrependChild(properties);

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

    /// <summary>
    /// Builds the paragraph a cell holds when the cell carries nested elements.
    /// </summary>
    /// <remarks>
    /// <para>
    /// A paragraph in a cell carries the same formatting as one in the body — the
    /// same <see cref="AppendParagraphProperties"/> builds it, so a property added
    /// to the model reaches a cell without this path knowing. It used to drop
    /// <see cref="WordParagraph.Alignment"/> entirely, so a right-aligned date put
    /// in a cell arrived left-aligned.
    /// </para>
    /// </remarks>
    private static Paragraph ToCellParagraph(WordParagraph p)
    {
        var properties = new DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties();
        AppendParagraphProperties(properties, p);

        var paragraph = new Paragraph();
        if (properties.ChildElements.Count > 0)
            paragraph.PrependChild(properties);

        foreach (var run in p.Runs)
        {
            // Same rule as the body: the paragraph is the baseline, a run refines it.
            paragraph.AppendChild(ToRun(run.Text, RunPropertyMapper.Resolve(run, p)));
        }

        return paragraph;
    }

    /// <summary>Maps the model's alignment onto <c>w:jc</c>.</summary>
    private static JustificationValues ToJustification(WordAlignment alignment) => alignment switch
    {
        WordAlignment.Center => JustificationValues.Center,
        WordAlignment.Right => JustificationValues.Right,
        WordAlignment.Justify => JustificationValues.Both,
        _ => JustificationValues.Left,
    };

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

    private static Paragraph BuildHyperlinkElement(MainDocumentPart mainDoc, WordHyperlink hl, string relationshipId)
    {
        var relUri = new System.Uri(hl.Url);

        // AddExternalRelationship returns the relationship, not its id — the id
        // is what r:id must name. Interpolating the object wrote its type name
        // ("DocumentFormat.OpenXml.Packaging.ExternalRelationship") as the id,
        // so every hyperlink referenced a relationship that did not exist and
        // the link was lost on both save and load. The id passed in is
        // deterministic (E.0), derived from the link's position in the document.
        var relId = mainDoc.AddExternalRelationship(
            "http://www.w3.org/1999/xlink", relUri, relationshipId).Id;

        var xml = $@"<w:p xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
  <w:hyperlink r:id=""{relId}"" xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">
    <w:r><w:t>{hl.Text}</w:t></w:r>
  </w:hyperlink></w:p>";

        return new Paragraph(xml);
    }

    private static Paragraph BuildListItemParagraph(WordListItem item, bool preserveSourceShape = false)
    {
        var pPr = new DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties();

        // The style this paragraph states. A loaded item carries the source's own
        // reference and it is written back whatever the numbering branch says: a list
        // Word writes *through a style* states its numbering, its spacing and its indent
        // in that style rather than on the paragraph, so a reference that is dropped
        // leaves all three unapplied and the document reflows in Word.
        //
        // A document built here states none, and takes the synthesized name — which a
        // pure round trip must not add. Those source paragraphs stated no style, and
        // adding one makes Word resolve the paragraph differently and repaginate the
        // whole document. The List Paragraph style carries contextualSpacing, so
        // consecutive bullets collapse the gap between them and, being style-scoped,
        // the collapse stops at the section header — the gap python-docx's List Bullet
        // gives. A direct contextualSpacing would collapse that gap too and the
        // sections would run together.
        var styleId = !string.IsNullOrEmpty(item.StyleName)
            ? item.StyleName
            : preserveSourceShape
                ? null
                : "ListParagraph";

        if (styleId is not null)
            pPr.AppendChild(new ParagraphStyleId { Val = styleId });

        // The indent is for a document built here (python-docx parity), expressed in the
        // model's unit (points) and built by the same helper the paragraph path uses. A
        // hanging indent (not a first-line one): the bullet sits at the line start (360
        // left, 360 hanging puts it at 0) and the numbering's tab stop lands the text at
        // 360 — Word's own List Bullet geometry. A list that states its own indent
        // overrides both numbers; null keeps the fixed 18/18. A pure round trip keeps
        // the source's shape instead, its numbering already stating the indent.
        if (!preserveSourceShape)
        {
            var left = item.LeftIndent ?? 18;
            var hanging = item.HangingIndent ?? 18;
            if (BuildIndentation(left, null, null, hanging) is { } indentation)
                pPr.AppendChild(indentation);
        }

        // The item's own paragraph mark, written the way the paragraph path writes one:
        // all four script slots, because the mark is the pilcrow — a high-ANSI character —
        // and a mark that states only the ascii face falls back to the document's default
        // on the line the mark stands at.
        if (item.MarkFontName is not null || item.MarkFontSizePt is not null
            || item.MarkFontSizeCs is not null || !string.IsNullOrEmpty(item.MarkLanguage)
            || item.MarkBold is not null || item.MarkItalic is not null
            || item.MarkColor is not null || item.MarkUnderline is not null
            || item.MarkBoldComplexScript is not null
            || item.MarkItalicComplexScript is not null)
        {
            // The same writer the paragraph path uses, for the same reason: the mark's
            // block is a CT_RPr and one place should own its order.
            var mark = new ParagraphMarkRunProperties();
            RunPropertyMapper.AppendRunFormatting(mark, new RunFormatting
            {
                FontName = item.MarkFontName,
                FontSize = item.MarkFontSizePt,
                FontSizeCs = item.MarkFontSizeCs,
                Language = item.MarkLanguage,
                Bold = item.MarkBold is true,
                Italic = item.MarkItalic is true,
                Color = item.MarkColor,
                UnderlineStyle = item.MarkUnderline,
                BoldCs = item.MarkBoldComplexScript is true,
                ItalicCs = item.MarkItalicComplexScript is true,
            });
            pPr.AppendChild(mark);
        }

        var para = new Paragraph();
        para.PrependChild(pPr);

        // The item's runs are what its text is written in, and they carry their own
        // formatting. An item built through AddBullet(text) holds no runs and reduces to
        // the single run it was built from, which is the shape this wrote before.
        var runs = item.Runs.Count > 0 ? item.Runs : [new WordRun(item.Text)];
        foreach (var run in runs)
        {
            var rPr = new RunProperties();
            RunPropertyMapper.AppendRunFormatting(rPr, RunPropertyMapper.Resolve(run));

            var runElement = new Run();
            if (rPr.ChildElements.Count > 0)
                runElement.AppendChild(rPr);

            AppendRunText(runElement, run.Text ?? string.Empty);
            para.AppendChild(runElement);
        }

        return para;
    }

    /// <summary>
    /// Writes the source document's own <c>word/numbering.xml</c> back verbatim, the
    /// same way settings and web settings are written back. The part is only created
    /// when every list item carries the numId it loaded with, so no body reference
    /// can dangle against it.
    /// </summary>
    private static void WritePreservedNumberingPart(MainDocumentPart main, byte[] preserved)
    {
        var numberingPart = main.AddNewPart<NumberingDefinitionsPart>();
        main.ChangeIdOfPart(numberingPart, "rIdNumbering");
        numberingPart.FeedData(new System.IO.MemoryStream(preserved));
    }

    /// <summary>
    /// The glyph and face Word's bullet template gives a level: the Symbol bullet,
    /// the Courier New circle and the Wingdings square — the set a document's own
    /// levels arrive with, so a round trip shows the same bullet at the same level.
    /// </summary>
    private static (string Glyph, string Font) BulletGlyph(int level) => level switch
    {
        0 => ("&#61623;", "Symbol"),
        1 => ("o", "Courier New"),
        _ => ("&#61607;", "Wingdings"),
    };

    private static string? BuildNumberingPart(MainDocumentPart main, DocumentModel model)
    {
        var numberingPart = main.AddNewPart<NumberingDefinitionsPart>();
        // A deterministic relationship id (E.0), so the same document always
        // names this part the same way.
        main.ChangeIdOfPart(numberingPart, "rIdNumbering");

        var items = model.Elements.OfType<WordListItem>().ToList();
        var bullets = items.Where(li => !li.IsNumbered).ToList();
        var numbers = items.Where(li => li.IsNumbered).ToList();

        // One level per numbering level the items sit at: the glyph names the bullet
        // and the indent carries the level's hanging geometry, the numbers the items
        // state when they load from a document and Word's template when they are
        // created. Without a lvlText the viewer has no bullet to draw.
        string Level(int level, bool bullet, IReadOnlyList<WordListItem> list)
        {
            var (glyph, font) = bullet ? BulletGlyph(level) : ("%1.", string.Empty);
            var stated = list.FirstOrDefault(li => li.IndentLevel == level);
            double left = stated?.LeftIndent ?? (bullet ? 18.0 * (level + 1) : 36.0 * (level + 1));
            double hanging = stated?.HangingIndent ?? 18.0;
            int leftTwips = (int)Math.Round(left * 20);
            int hangingTwips = (int)Math.Round(hanging * 20);
            string face = bullet
                ? $"<w:rPr><w:rFonts w:ascii=\"{font}\" w:hAnsi=\"{font}\" w:hint=\"default\"/></w:rPr>"
                : string.Empty;

            return $"<w:lvl w:ilvl=\"{level}\">" +
                   "<w:start w:val=\"1\"/>" +
                   (bullet ? "<w:numFmt w:val=\"bullet\"/>" : "<w:numFmt w:val=\"decimal\"/>") +
                   $"<w:lvlText w:val=\"{glyph}\"/>" +
                   "<w:lvlJc w:val=\"left\"/>" +
                   $"<w:pPr><w:tabs><w:tab w:val=\"num\" w:pos=\"{leftTwips}\"/></w:tabs>" +
                   $"<w:ind w:left=\"{leftTwips}\" w:hanging=\"{hangingTwips}\"/></w:pPr>" +
                   face +
                   "</w:lvl>";
        }

        var xml = new System.Text.StringBuilder();
        xml.Append("<?xml version=\"1.0\" encoding=\"utf-8\"?>")
           .Append("<w:numbering xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">");

        if (bullets.Count > 0)
        {
            xml.Append("<w:abstractNum w:abstractNumId=\"0\">");
            for (int level = 0; level <= bullets.Max(li => li.IndentLevel); level++)
                xml.Append(Level(level, bullet: true, bullets));
            xml.Append("</w:abstractNum>");
        }

        if (numbers.Count > 0)
        {
            xml.Append("<w:abstractNum w:abstractNumId=\"1\">");
            for (int level = 0; level <= numbers.Max(li => li.IndentLevel); level++)
                xml.Append(Level(level, bullet: false, numbers));
            xml.Append("</w:abstractNum>");
        }

        xml.Append("<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num>");
        if (numbers.Count > 0)
            xml.Append("<w:num w:numId=\"2\"><w:abstractNumId w:val=\"1\"/></w:num>");
        xml.Append("</w:numbering>");

        using var ms = new System.IO.MemoryStream(System.Text.Encoding.UTF8.GetBytes(xml.ToString()));
        numberingPart.FeedData(ms);

        return "1"; // numId base to reference
    }

    private static void ApplyNumberingProperties(
        Paragraph para, string numId, int level)
    {
        // Remove the old pPr from para and rebuild it with numbering reference
        var existingPPr = (ParagraphProperties?)para.ChildElements.FirstOrDefault(e => e is ParagraphProperties);
        if (existingPPr != null)
            para.RemoveChild(existingPPr);

        var newPPr = new DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties();
        var numPrXml = $"<w:numPr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
                       $"<w:ilvl w:val=\"{level}\"/><w:numId w:val=\"{numId}\"/></w:numPr>";

        newPPr.InnerXml = numPrXml;
        if (existingPPr != null)
        {
            // CT_PPr order: pStyle precedes numPr — the style clone goes in
            // first, everything else after the numbering reference.
            foreach (var child in existingPPr.ChildElements.Where(c => c.LocalName == "pStyle"))
                newPPr.InsertAt(child.CloneNode(true), 0);
            foreach (var child in existingPPr.ChildElements.ToList())
                if (child.LocalName != "pStyle")
                    newPPr.AppendChild(child.CloneNode(true));
        }

        para.PrependChild(newPPr);
    }

    #endregion
}
