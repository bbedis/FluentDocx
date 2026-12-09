using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Reads .docx via <c>DocumentFormat.OpenXml</c>. Implementation of <see cref="IDocxLoader"/>.
/// Parses paragraphs, headings, tables, images, hyperlinks, lists, and document properties.
/// Wraps each element extraction in try/catch to produce best-effort partial loads.
/// </summary>
public sealed class OpenXmlDocxLoader : IDocxLoader
{
    /// <inheritdoc />
    public void Load(WordDocument target, Stream source)
    {
        ArgumentNullException.ThrowIfNull(target);
        ArgumentNullException.ThrowIfNull(source);

        using var doc = WordprocessingDocument.Open(source, false);
        var mainPart = doc.MainDocumentPart;
        if (mainPart?.Document?.Body == null)
            return;

        // Extract numbering definitions to detect bullet/numbered paragraphs.
        var (bulletNumIds, numberedNumIds) = ExtractNumberingInfo(doc);

        // Resolve note text once per load so a w:footnoteReference / w:endnoteReference
        // in the body can be turned back into a model element.
        var notes = ExtractNoteTexts(doc);

        // Same for comments, which live in their own part.
        var comments = ExtractComments(doc);

        // Page geometry (v7 Phase G): the last body-level sectPr carries the page size
        // and margins. Loaded into the model so a renderer can honour them; absent
        // elements leave the model's nulls in place — "unset" stays "unset".
        try { ExtractPageSetup(target, mainPart); }
        catch { /* Best-effort: a document without readable geometry still loads. */ }

        // One pass over the body's children in document order: a document whose
        // paragraphs and tables interleave must load interleaved, so the extraction
        // dispatches per element instead of sweeping each type in its own pass.
        foreach (OpenXmlElement element in mainPart.Document.Body.ChildElements)
        {
            try
            {
                switch (element)
                {
                    case Paragraph paragraph:
                        if (paragraph.Elements<Hyperlink>().Any())
                            ExtractHyperlinks(target, paragraph, mainPart);
                        else if (IsListParagraph(paragraph, bulletNumIds))
                            ExtractListParagraph(target, paragraph, isNumbered: false);
                        else if (IsListParagraph(paragraph, numberedNumIds))
                            ExtractListParagraph(target, paragraph, isNumbered: true);
                        else
                            ExtractParagraph(target, paragraph, notes, comments);
                        break;

                    case Table table:
                        ExtractTable(target, table);
                        break;

                    case SdtBlock sdt:
                        ExtractContentControl(target, sdt);
                        break;
                }
            }
            catch { /* Best-effort: skip failing elements. */ }
        }

        // Named styles last: the body has to be read first for the references to
        // collect, and a document whose styles part is unreadable still loads — the
        // paragraphs keep whatever the runs state directly.
        try { RegisterReferencedStyles(target, doc); }
        catch { /* Best-effort: a document without readable styles still loads. */ }
    }

    /// <summary>
    /// Registers the named styles the body references — a paragraph's <c>w:pStyle</c>
    /// or a table's <c>w:tblStyle</c> — from the package's styles part, so a renderer
    /// resolves them the way Word shows them instead of falling back to a convention.
    /// Only the referenced ones are registered: an unread styles part would otherwise
    /// re-save as a package carrying every built-in style the foreign document had,
    /// most of them never mentioned again.
    /// </summary>
    private static void RegisterReferencedStyles(WordDocument target, WordprocessingDocument doc)
    {
        var stylesPart = doc.MainDocumentPart?.StyleDefinitionsPart;
        if (stylesPart?.Styles is null)
            return;

        var referenced = new HashSet<string>(StringComparer.Ordinal);
        foreach (var element in target.Model.Elements)
        {
            switch (element)
            {
                case WordParagraph { StyleName: { Length: > 0 } paragraphStyle }:
                    referenced.Add(paragraphStyle);
                    break;
                case WordTable { StyleName: { Length: > 0 } tableStyle }:
                    referenced.Add(tableStyle);
                    break;
            }
        }

        if (referenced.Count == 0)
            return;

        foreach (Style style in stylesPart.Styles.Elements<Style>())
        {
            var styleId = style.StyleId?.Value;
            if (styleId is null || !referenced.Contains(styleId))
                continue;

            var wordStyle = new WordStyle(styleId);

            if (style.GetFirstChild<StyleParagraphProperties>()?.Justification is Justification justification)
            {
                wordStyle.Alignment = justification.Val?.ToString() switch
                {
                    "center" => WordAlignment.Center,
                    "right" => WordAlignment.Right,
                    "both" => WordAlignment.Justify,
                    _ => null,
                };
            }

            if (style.GetFirstChild<StyleRunProperties>() is { } runProperties)
            {
                wordStyle.Bold = ReadOnOff(runProperties.Bold);
                wordStyle.Italic = ReadOnOff(runProperties.Italic);

                if (runProperties.FontSize is FontSize fontSizeElem &&
                    fontSizeElem.Val != null &&
                    int.TryParse(fontSizeElem.Val.ToString(), out var halfPoints))
                    wordStyle.FontSize = halfPoints / 2.0;

                if (runProperties.RunFonts is RunFonts runFonts && runFonts.Ascii != null)
                    wordStyle.FontName = runFonts.Ascii.ToString();

                var colorHex = runProperties.Color?.Val?.ToString()?.TrimStart('#');
                if (colorHex is { Length: 6 } &&
                    long.TryParse(colorHex, System.Globalization.NumberStyles.HexNumber,
                        System.Globalization.CultureInfo.InvariantCulture, out _))
                    wordStyle.Color = WordColor.FromHex(colorHex);
            }

            target.Model.DefineStyle(wordStyle);
        }
    }

    /// <summary>
    /// Turns the <c>w:hyperlink</c> elements a paragraph carries back into
    /// <see cref="WordHyperlink"/> model elements: the text comes from the runs
    /// inside the link, the URL from the relationship its <c>r:id</c> names.
    /// </summary>
    /// <remarks>
    /// <para>
    /// This is the read side of the round-trip the loader's docstring already
    /// promised. The serializer emits a hyperlink as a paragraph whose only
    /// content is the link, so the common case is one link per paragraph.
    /// </para>
    /// <para>
    /// A relationship that cannot be resolved — no <c>r:id</c>, or one that is
    /// not external — loses the link but not the text: the text is recovered as
    /// an ordinary paragraph rather than dropped. Runs outside the link are
    /// recovered the same way; the model cannot interleave a link with
    /// surrounding text, so a foreign document that does is read as the link
    /// followed by the text, best-effort.
    /// </para>
    /// </remarks>
    private static void ExtractHyperlinks(WordDocument target, Paragraph paragraph, MainDocumentPart mainPart)
    {
        foreach (Hyperlink hyperlink in paragraph.Elements<Hyperlink>())
        {
            var text = string.Concat(hyperlink.Descendants<Text>().Select(t => t.Text));

            // Resolving an id the part does not carry throws; that is the
            // unresolvable case, not a reason to drop the paragraph. Caught
            // here so the text below still recovers — the loader is
            // best-effort per element everywhere else too.
            string? url = null;
            if (hyperlink.Id?.Value is string id)
            {
                try { url = mainPart.GetExternalRelationship(id)?.Uri?.ToString(); }
                catch { url = null; }
            }

            if (url is not null)
                target.AddElement(new WordHyperlink(text, url));
            else
                target.AddElement(new WordParagraph(text));
        }

        // Recover any text outside the links so nothing is silently lost. The
        // serializer's hyperlink-only paragraphs have none, so this is the
        // foreign-document path.
        var surrounding = new System.Text.StringBuilder();
        foreach (Run run in paragraph.Elements<Run>())
            foreach (Text textElement in run.Elements<Text>())
                if (!string.IsNullOrEmpty(textElement.Text))
                    surrounding.Append(textElement.Text);

        if (surrounding.Length > 0)
            target.AddElement(new WordParagraph(surrounding.ToString()));
    }

    /// <summary>
    /// Turns a <c>w:sdt</c> back into a <see cref="WordContentControl"/>: <c>w:sdtPr</c>
    /// carries the tag and the alias, <c>w:sdtContent</c> the text.
    /// </summary>
    /// <remarks>
    /// A control with no <c>w:tag</c> is skipped. The tag is what makes the region
    /// identifiable, and without one there is nothing for the model to name it by.
    /// </remarks>
    private static void ExtractContentControl(WordDocument target, SdtBlock sdt)
    {
        var tag = sdt.SdtProperties?.Descendants<Tag>().FirstOrDefault()?.Val?.Value;
        if (string.IsNullOrEmpty(tag))
            return;

        var alias = sdt.SdtProperties?.Descendants<SdtAlias>().FirstOrDefault()?.Val?.Value;
        var text = sdt.SdtContentBlock?.Descendants<Text>().FirstOrDefault()?.Text ?? string.Empty;

        target.AddElement(new WordContentControl(tag) { Alias = alias, Text = text });
    }

    /// <inheritdoc />
    public WordProperties ExtractProperties(Stream source)
    {
        ArgumentNullException.ThrowIfNull(source);

        var ms = new MemoryStream();
        source.CopyTo(ms);
        ms.Seek(0, SeekOrigin.Begin);

        using var doc = WordprocessingDocument.Open(ms, false);
        return new WordProperties
        {
            Author   = doc.PackageProperties.Creator,
            Title    = doc.PackageProperties.Title,
            Subject  = doc.PackageProperties.Subject,
            // Keywords reads back from the OPC keywords field it was written to.
            // It used to read from Description, which the serializer never wrote
            // to — an asymmetry that lost keywords on every round-trip and would
            // collide with the Comments field below.
            Keywords = doc.PackageProperties.Keywords,
            Comments = doc.PackageProperties.Description,
            Category = doc.PackageProperties.Category,
            LastModifiedBy = doc.PackageProperties.LastModifiedBy,
            Revision = doc.PackageProperties.Revision,
            Version  = doc.PackageProperties.Version,
            Created  = doc.PackageProperties.Created as DateTime?,
            Modified = doc.PackageProperties.Modified as DateTime?,
        };
    }

    #region Numbering Info

    /// <summary>
    /// Extracts bullet and numbered numId mappings from numbering definitions.
    /// Returns a tuple of (bulletNumIds, numberedNumIds).
    /// </summary>
    private static (HashSet<int> bullets, HashSet<int> numbered) ExtractNumberingInfo(WordprocessingDocument doc)
    {
        var bullets = new HashSet<int>();
        var numbered = new HashSet<int>();
        var numberingPart = doc.MainDocumentPart?.NumberingDefinitionsPart;
        if (numberingPart?.Numbering == null) return (bullets, numbered);

        // Parse the numbering part as raw XML so we robustly map each <w:num> to its
        // <w:numFmt> via the referenced abstractNum, tolerating hand-written parts.
        string xml;
        using (var outMs = new MemoryStream())
        {
            numberingPart.Numbering.Save(outMs);
            xml = System.Text.Encoding.UTF8.GetString(outMs.ToArray());
        }

        var xdoc = System.Xml.Linq.XDocument.Parse(xml);
        var root = xdoc.Root;
        if (root == null) return (bullets, numbered);
        var w = root.Name.Namespace;

        // abstractNumId -> numFmt value
        var fmtByAbstract = new Dictionary<string, string>();
        foreach (var an in root.Elements(w + "abstractNum"))
        {
            var id = an.Attribute(w + "abstractNumId")?.Value;
            var fmt = an.Descendants(w + "numFmt").FirstOrDefault()?.Attribute(w + "val")?.Value;
            if (id != null && fmt != null)
                fmtByAbstract[id] = fmt;
        }

        foreach (var num in root.Elements(w + "num"))
        {
            // w:numId is an attribute on <w:num>, not a child element.
            var numIdStr = num.Attribute(w + "numId")?.Value;
            if (numIdStr == null || !int.TryParse(numIdStr, out var numId))
                continue;

            // The abstract reference may be the standard <w:abstractNumId> or a
            // legacy <w:lsPr w:abstractNumId=".."> wrapper.
            var absId = num.Elements(w + "abstractNumId").FirstOrDefault()?.Attribute(w + "val")?.Value
                       ?? num.Descendants(w + "lsPr").FirstOrDefault()?.Attribute(w + "abstractNumId")?.Value;
            if (absId == null || !fmtByAbstract.TryGetValue(absId, out var fmt))
                continue;

            if (fmt == "bullet")
                bullets.Add(numId);
            else if (fmt is "decimal" or "number" or "upperRoman" or "lowerRoman"
                   or "upperAlpha" or "lowerAlpha" or "ordinal" or "cardinalText")
                numbered.Add(numId);
        }

        return (bullets, numbered);
    }

    private static bool IsListParagraph(Paragraph para, HashSet<int> numIds)
    {
        var numPr = para.ParagraphProperties?.NumberingProperties;
        if (numPr?.NumberingId?.Val?.ToString() is string idStr &&
            int.TryParse(idStr, out var id) &&
            numIds.Contains(id))
            return true;
        return false;
    }

    #endregion

    #region Paragraph Parsing

    /// <summary>
    /// Reads a twips value carried as a string attribute, or reports that it is
    /// absent or unparseable — the load is best-effort per element, so an odd
    /// attribute must not take the content with it.
    /// </summary>
    private static bool TryTwips(StringValue? value, out int twips)
    {
        twips = 0;
        return value?.Value != null &&
               int.TryParse(value.Value.ToString(), out twips);
    }

    /// <summary>
    /// Maps a <c>w:tab</c> value back onto the model's enumeration, defaulting
    /// to <see cref="WordTabAlignment.Left"/> for a stop this library does not
    /// know — a stop whose alignment is unreadable is still a stop.
    /// </summary>
    private static WordTabAlignment ParseTabAlignment(string? value) => value switch
    {
        "center" => WordTabAlignment.Center,
        "right" => WordTabAlignment.Right,
        "decimal" => WordTabAlignment.Decimal,
        "bar" => WordTabAlignment.Bar,
        _ => WordTabAlignment.Left,
    };

    /// <summary>
    /// Maps a <c>w:tab</c> leader back onto the model's enumeration, or
    /// <see langword="null"/> when no leader is stated or it is not one this
    /// library knows — a stop with no readable leader is a stop with no leader.
    /// </summary>
    private static WordTabLeader? ParseTabLeader(string? value) => value switch
    {
        "dot" => WordTabLeader.Dot,
        "heavy" => WordTabLeader.Heavy,
        "hyphen" => WordTabLeader.Hyphen,
        "middleDot" => WordTabLeader.MiddleDot,
        "underscore" => WordTabLeader.Underscore,
        "none" => WordTabLeader.None,
        _ => null,
    };

    /// <summary>
    /// Maps a <c>w:u</c> value back onto the model's enumeration, or
    /// <see langword="null"/> when it is not one this library knows.
    /// </summary>
    private static WordUnderline? ParseUnderline(string value) => value switch
    {
        "none" => WordUnderline.None,
        "single" => WordUnderline.Single,
        "words" => WordUnderline.Words,
        "double" => WordUnderline.Double,
        "dotted" => WordUnderline.Dotted,
        "dottedHeavy" => WordUnderline.DottedHeavy,
        "dashedHeavy" => WordUnderline.DashedHeavy,
        "dashLong" => WordUnderline.DashLong,
        "dashLongHeavy" => WordUnderline.DashLongHeavy,
        "wave" => WordUnderline.Wave,
        "wavyHeavy" => WordUnderline.WavyHeavy,
        "wavyDouble" => WordUnderline.WavyDouble,
        "thick" => WordUnderline.Thick,
        "dash" => WordUnderline.Dash,
        "dotDash" => WordUnderline.DotDash,
        "dotDotDash" => WordUnderline.DotDotDash,
        "dashDotHeavy" => WordUnderline.DashDotHeavy,
        "dashDotDotHeavy" => WordUnderline.DashDotDotHeavy,
        _ => null,
    };

    /// <summary>
    /// Maps a <c>w:highlight</c> value back onto the model's enumeration, or
    /// <see langword="null"/> when it is not one this library knows.
    /// </summary>
    private static WordHighlight? ParseHighlight(string value) => value switch
    {
        "black" => WordHighlight.Black,
        "blue" => WordHighlight.Blue,
        "cyan" => WordHighlight.Cyan,
        "darkBlue" => WordHighlight.DarkBlue,
        "darkCyan" => WordHighlight.DarkCyan,
        "darkGreen" => WordHighlight.DarkGreen,
        "darkMagenta" => WordHighlight.DarkMagenta,
        "darkRed" => WordHighlight.DarkRed,
        "darkYellow" => WordHighlight.DarkYellow,
        "green" => WordHighlight.Green,
        "lightGray" => WordHighlight.LightGray,
        "magenta" => WordHighlight.Magenta,
        "red" => WordHighlight.Red,
        "white" => WordHighlight.White,
        "yellow" => WordHighlight.Yellow,
        _ => null,
    };

    private static void ExtractListParagraph(WordDocument target, Paragraph paragraph, bool isNumbered = true)
    {
        var textBuilder = new System.Text.StringBuilder();
        foreach (Run run in paragraph.Elements<Run>())
            foreach (Text textEl in run.Elements<Text>())
                if (!string.IsNullOrEmpty(textEl.Text))
                    textBuilder.Append(textEl.Text);

        target.AddElement(new WordListItem(textBuilder.ToString(), isNumbered));
    }

    #region Notes (footnotes / endnotes)

    /// <summary>
    /// Note text keyed by reference id, resolved once per load.
    /// </summary>
    /// <param name="Footnotes">Footnote id → text.</param>
    /// <param name="Endnotes">Endnote id → text.</param>
    private sealed record NoteTexts(
        IReadOnlyDictionary<int, string> Footnotes,
        IReadOnlyDictionary<int, string> Endnotes)
    {
        /// <summary>An empty pair, used when the document has no notes parts.</summary>
        public static NoteTexts Empty { get; } =
            new(new Dictionary<int, string>(), new Dictionary<int, string>());
    }

    /// <summary>
    /// Reads the footnotes and endnotes parts into id → text maps, skipping the two
    /// entries Word reserves for its separators (which carry a <c>w:type</c>).
    /// </summary>
    /// <remarks>
    /// Note ids are modelled as <see cref="int"/> in the document model, so ids outside
    /// that range are skipped rather than truncated.
    /// </remarks>
    private static NoteTexts ExtractNoteTexts(WordprocessingDocument doc)
    {
        var footnotes = new Dictionary<int, string>();
        var endnotes = new Dictionary<int, string>();

        foreach (var footnote in doc.MainDocumentPart?.FootnotesPart?.Footnotes?.Elements<Footnote>() ?? [])
            if (footnote.Type is null && ToNoteId(footnote.Id) is int footnoteId)
                footnotes[footnoteId] = footnote.InnerText;

        foreach (var endnote in doc.MainDocumentPart?.EndnotesPart?.Endnotes?.Elements<Endnote>() ?? [])
            if (endnote.Type is null && ToNoteId(endnote.Id) is int endnoteId)
                endnotes[endnoteId] = endnote.InnerText;

        return footnotes.Count == 0 && endnotes.Count == 0
            ? NoteTexts.Empty
            : new NoteTexts(footnotes, endnotes);
    }

    /// <summary>Narrows an OOXML note id (<see cref="long"/>?) to the model's <see cref="int"/>.</summary>
    private static int? ToNoteId(IntegerValue? id)
        => id?.Value is long value and >= int.MinValue and <= int.MaxValue ? (int)value : null;

    /// <summary>
    /// Appends a model element for every note referenced by <paramref name="paragraph"/>,
    /// preserving the original reference number so a re-save keeps the same ids.
    /// </summary>
    private static void ExtractNoteReferences(WordDocument target, Paragraph paragraph, NoteTexts notes)
    {
        foreach (var run in paragraph.Elements<Run>())
        {
            foreach (var reference in run.Elements<FootnoteReference>())
                if (ToNoteId(reference.Id) is int footnoteId &&
                    notes.Footnotes.TryGetValue(footnoteId, out var footnoteText))
                    target.AddElement(new WordFootnote(footnoteText) { ReferenceNumber = footnoteId });

            foreach (var reference in run.Elements<EndnoteReference>())
                if (ToNoteId(reference.Id) is int endnoteId &&
                    notes.Endnotes.TryGetValue(endnoteId, out var endnoteText))
                    target.AddElement(new WordEndnote(endnoteText) { ReferenceNumber = endnoteId });
        }
    }

    #endregion

    #region Comments

    /// <summary>
    /// The parts of a comment that the comments part carries, decoupled from the
    /// model element so each reference can build its own instance.
    /// </summary>
    /// <param name="Text">Comment body.</param>
    /// <param name="Author">Attributed author.</param>
    /// <param name="Initials">Author initials.</param>
    /// <param name="Date">Creation date.</param>
    private sealed record CommentData(string Text, string Author, string? Initials, DateTime? Date);

    /// <summary>
    /// Reads the comments part into an id → comment map. Comment ids are strings in
    /// OOXML but <see cref="int"/> in the model, so non-numeric ids are skipped.
    /// </summary>
    private static IReadOnlyDictionary<int, CommentData> ExtractComments(WordprocessingDocument doc)
    {
        var comments = new Dictionary<int, CommentData>();

        foreach (var comment in doc.MainDocumentPart?.WordprocessingCommentsPart?.Comments?.Elements<Comment>() ?? [])
        {
            if (!int.TryParse(comment.Id?.Value, System.Globalization.NumberStyles.Integer,
                    System.Globalization.CultureInfo.InvariantCulture, out var id))
                continue;

            comments[id] = new CommentData(
                comment.InnerText,
                comment.Author?.Value ?? string.Empty,
                comment.Initials?.Value,
                comment.Date?.Value);
        }

        return comments;
    }

    /// <summary>
    /// Appends a model comment for every <c>w:commentReference</c> in
    /// <paramref name="paragraph"/> whose id resolves in the comments part. A fresh
    /// element is built per reference so two references never share one instance.
    /// </summary>
    private static void ExtractCommentReferences(WordDocument target, Paragraph paragraph, IReadOnlyDictionary<int, CommentData> comments)
    {
        if (comments.Count == 0)
            return;

        foreach (var run in paragraph.Elements<Run>())
            foreach (var reference in run.Elements<CommentReference>())
                if (int.TryParse(reference.Id?.Value, System.Globalization.NumberStyles.Integer,
                        System.Globalization.CultureInfo.InvariantCulture, out var id) &&
                    comments.TryGetValue(id, out var data))
                    target.AddElement(new WordComment(data.Text)
                    {
                        Author = data.Author,
                        Initials = data.Initials,
                        Date = data.Date,
                        CommentId = id,
                    });
    }

    #endregion

    private static void ExtractParagraph(WordDocument target, Paragraph paragraph, NoteTexts notes, IReadOnlyDictionary<int, CommentData> comments)
    {
        var wordParagraph = BuildParagraph(paragraph);
        target.AddElement(wordParagraph);
        ExtractNoteReferences(target, paragraph, notes);
        ExtractCommentReferences(target, paragraph, comments);
    }

    /// <summary>
    /// Builds the model paragraph one <c>w:p</c> carries: the paragraph properties from
    /// its <c>w:pPr</c> and one <see cref="WordRun"/> per <c>w:r</c>, each carrying its
    /// own <c>w:rPr</c> — the run is where the formatting lives, so a paragraph whose
    /// runs disagree (a bold label followed by plain text) stays disagreeing instead of
    /// being flattened to whichever run stated last.
    /// </summary>
    private static WordParagraph BuildParagraph(Paragraph paragraph)
    {
        var pPr = paragraph.ParagraphProperties;

        var textBuilder = new System.Text.StringBuilder();
        var hasBold   = false;
        var hasItalic = false;
        var hasUnderline = false;
        var hasStrike = false;
        WordVerticalTextAlignment? verticalText = null;
        WordHighlight? highlight = null;
        WordUnderline? underlineStyle = null;
        var allCaps = false;
        var smallCaps = false;
        var doubleStrike = false;
        var emboss = false;
        var imprint = false;
        var hidden = false;
        var webHidden = false;
        var noProof = false;
        var outline = false;
        var shadow = false;
        var rightToLeft = false;
        var complexScript = false;
        var specVanish = false;
        var snapToGrid = false;
        double? characterSpacing = null;
        double? fontSize = null;
        string? fontName = null;
        int? headingLevel = null;
        WordAlignment? alignment = null;
        double? spacingBefore = null;
        double? spacingAfter = null;
        double? lineSpacing = null;
        WordLineSpacingRule? lineSpacingRule = null;
        double? leftIndent = null;
        double? rightIndent = null;
        double? firstLineIndent = null;
        double? hangingIndent = null;
        var tabStops = new List<WordTabStop>();
        var keepWithNext = false;
        var keepLines = false;
        var pageBreakBefore = false;
        var widowControl = false;

        foreach (Run run in paragraph.Elements<Run>())
        {
            if (run.RunProperties is RunProperties rPr)
            {
                if (rPr.Bold is Bold) hasBold = true;
                if (rPr.Italic is Italic) hasItalic = true;

                // w:u carries either a plain single line or a named style. "none"
                // is an explicit clear; any other named value is an underline style.
                if (rPr.Underline is Underline underline)
                {
                    switch (underline.Val?.ToString())
                    {
                        case null or "single":
                            hasUnderline = true;
                            break;
                        case "none":
                            underlineStyle = WordUnderline.None;
                            break;
                        default:
                            underlineStyle = ParseUnderline(underline.Val!.ToString()!);
                            break;
                    }
                }

                if (rPr.Strike is Strike) hasStrike = true;

                // Run decorations (D4.1) — presence reads as stated, the same
                // granularity the bold/italic read above uses.
                if (rPr.Caps is not null)           allCaps = true;
                if (rPr.SmallCaps is not null)       smallCaps = true;
                if (rPr.DoubleStrike is not null)    doubleStrike = true;
                if (rPr.Emboss is not null)          emboss = true;
                if (rPr.Imprint is not null)         imprint = true;
                if (rPr.Vanish is not null)          hidden = true;
                if (rPr.WebHidden is not null)       webHidden = true;
                if (rPr.NoProof is not null)         noProof = true;
                if (rPr.Outline is not null)         outline = true;
                if (rPr.Shadow is not null)          shadow = true;
                if (rPr.RightToLeftText is not null) rightToLeft = true;
                if (rPr.ComplexScript is not null)   complexScript = true;
                if (rPr.SpecVanish is not null)      specVanish = true;
                if (rPr.SnapToGrid is not null)      snapToGrid = true;

                if (rPr.VerticalTextAlignment?.Val?.ToString() is string align)
                    verticalText = align switch
                    {
                        "subscript" => WordVerticalTextAlignment.Subscript,
                        "superscript" => WordVerticalTextAlignment.Superscript,
                        _ => verticalText,
                    };

                if (rPr.Highlight?.Val?.ToString() is string highlightName)
                    highlight = ParseHighlight(highlightName) ?? highlight;

                // rPr w:spacing is character spacing in twentieths of a point.
                if (rPr.Spacing?.Val is { Value: int spacingTwips })
                    characterSpacing = spacingTwips / 20.0;

                if (rPr.FontSize is FontSize fontSizeElem &&
                    fontSizeElem.Val != null &&
                    int.TryParse(fontSizeElem.Val.ToString(), out var halfPoints))
                    fontSize = halfPoints / 2.0;
                if (rPr.RunFonts is RunFonts runFonts && runFonts.Ascii != null)
                    fontName = runFonts.Ascii.ToString();
            }

            // Read the run's children in document order: a w:tab is a literal
            // tab in the text, so a re-save reproduces the same paragraph.
            foreach (OpenXmlElement child in run.Elements())
            {
                if (child is Text textElement && !string.IsNullOrEmpty(textElement.Text))
                    textBuilder.Append(textElement.Text);
                else if (child is TabChar)
                    textBuilder.Append('\t');
            }
        }

        var text = textBuilder.ToString();

        string? styleId = null;

        if (pPr is not null)
        {
            string? sVal = pPr.ParagraphStyleId?.Val;
            if (!string.IsNullOrEmpty(sVal))
            {
                styleId = sVal;
                const string headingPrefix = "Heading";
                if (sVal.StartsWith(headingPrefix, StringComparison.OrdinalIgnoreCase))
                {
                    var levelStr = sVal.Substring(headingPrefix.Length);
                    if (int.TryParse(levelStr, out var level) && level >= 1 && level <= 9)
                        headingLevel = level;
                }
            }

            if (pPr.Justification is Justification j)
                switch (j.Val?.ToString())
                {
                    case "center": alignment = WordAlignment.Center; break;
                    case "right":  alignment = WordAlignment.Right; break;
                    case "both":   alignment = WordAlignment.Justify; break;
                }

            if (pPr.SpacingBetweenLines is SpacingBetweenLines spacing)
            {
                if (spacing.Before is StringValue before && before.Value != null &&
                    int.TryParse(before.Value.ToString(), out var beforeTwips))
                    spacingBefore = beforeTwips / 20.0;
                if (spacing.After is StringValue after && after.Value != null &&
                    int.TryParse(after.Value.ToString(), out var afterTwips))
                    spacingAfter = afterTwips / 20.0;

                // The rule changes the unit of the line value: a multiple of
                // single spacing under auto, a height in points under
                // exact/atLeast. Only those two read back as an explicit rule —
                // auto (and no rule) canonicalise to the multiple reading, which
                // is what Single and Multiple both serialise to anyway.
                if (spacing.Line is StringValue line && line.Value != null &&
                    int.TryParse(line.Value.ToString(), out var lineValue))
                {
                    switch (spacing.LineRule?.ToString())
                    {
                        case "exact":
                            lineSpacing = lineValue / 20.0;
                            lineSpacingRule = WordLineSpacingRule.Exactly;
                            break;
                        case "atLeast":
                            lineSpacing = lineValue / 20.0;
                            lineSpacingRule = WordLineSpacingRule.AtLeast;
                            break;
                        default:
                            lineSpacing = lineValue / 240.0;
                            break;
                    }
                }
            }

            if (pPr.Indentation is Indentation indentation)
            {
                if (TryTwips(indentation.Left, out var left))      leftIndent = left / 20.0;
                if (TryTwips(indentation.Right, out var right))    rightIndent = right / 20.0;
                if (TryTwips(indentation.FirstLine, out var first)) firstLineIndent = first / 20.0;
                else if (TryTwips(indentation.Hanging, out var hanging)) hangingIndent = hanging / 20.0;
            }

            if (pPr.Tabs is Tabs tabs)
                foreach (TabStop stop in tabs.Elements<TabStop>())
                    // w:tab's position is an integer twips value, unlike the
                    // string-carried lengths on w:ind.
                    if (stop.Position?.Value is int position)
                        tabStops.Add(new WordTabStop(
                            position / 20.0,
                            ParseTabAlignment(stop.Val?.ToString()),
                            ParseTabLeader(stop.Leader?.ToString())));

            if (pPr.KeepNext is not null)  keepWithNext = true;
            if (pPr.KeepLines is not null) keepLines = true;
            if (pPr.PageBreakBefore is not null) pageBreakBefore = true;
            if (pPr.WidowControl is not null) widowControl = true;
        }

        var wordParagraph = new WordParagraph(text);

        // The runs carry the per-span formatting, and the runs are read first: across
        // several runs each run's own rPr is the truth, and hoisting one run's
        // statement to the paragraph would bleed it over the runs that said otherwise.
        // A single-run paragraph has no such conflict, so its run's statement also
        // answers at the paragraph — the flat reading consumers of the model expect.
        var runs = BuildRuns(paragraph);
        bool hoist = runs.Count <= 1;

        if (hoist)
        {
            if (hasBold)   wordParagraph.Bold   = true;
            if (hasItalic) wordParagraph.Italic = true;
            if (hasUnderline) wordParagraph.Underline = true;
            if (hasStrike) wordParagraph.Strike = true;
            wordParagraph.VerticalText = verticalText;
            wordParagraph.Highlight = highlight;
            wordParagraph.CharacterSpacing = characterSpacing;
            wordParagraph.UnderlineStyle = underlineStyle;
            wordParagraph.AllCaps = allCaps ? true : null;
            wordParagraph.SmallCaps = smallCaps ? true : null;
            wordParagraph.DoubleStrike = doubleStrike ? true : null;
            wordParagraph.Emboss = emboss ? true : null;
            wordParagraph.Imprint = imprint ? true : null;
            wordParagraph.Hidden = hidden ? true : null;
            wordParagraph.WebHidden = webHidden ? true : null;
            wordParagraph.NoProof = noProof ? true : null;
            wordParagraph.Outline = outline ? true : null;
            wordParagraph.Shadow = shadow ? true : null;
            wordParagraph.RightToLeft = rightToLeft ? true : null;
            wordParagraph.ComplexScript = complexScript ? true : null;
            wordParagraph.SpecVanish = specVanish ? true : null;
            wordParagraph.SnapToGrid = snapToGrid ? true : null;
            wordParagraph.FontSize = fontSize;
            wordParagraph.FontName = fontName;
        }

        wordParagraph.StyleName = styleId;
        wordParagraph.HeadingLevel = headingLevel;
        wordParagraph.Alignment = alignment;
        wordParagraph.SpacingBefore = spacingBefore;
        wordParagraph.SpacingAfter = spacingAfter;
        wordParagraph.LineSpacing = lineSpacing;
        wordParagraph.LineSpacingRule = lineSpacingRule;
        wordParagraph.LeftIndent = leftIndent;
        wordParagraph.RightIndent = rightIndent;
        wordParagraph.FirstLineIndent = firstLineIndent;
        wordParagraph.HangingIndent = hangingIndent;
        foreach (var stop in tabStops)
            wordParagraph.TabStops.Add(stop);
        wordParagraph.KeepWithNext = keepWithNext;
        wordParagraph.KeepLines = keepLines;
        wordParagraph.PageBreakBefore = pageBreakBefore;
        wordParagraph.WidowControl = widowControl;

        if (runs.Count > 0)
            wordParagraph.SetRuns(runs);

        return wordParagraph;
    }

    /// <summary>
    /// One <see cref="WordRun"/> per <c>w:r</c> that carries text, each with the
    /// formatting its own <c>w:rPr</c> states. A run with no text carries no ink, so
    /// it is dropped rather than laid out as an empty span.
    /// </summary>
    private static List<WordRun> BuildRuns(Paragraph paragraph)
    {
        var runs = new List<WordRun>();

        foreach (Run run in paragraph.Elements<Run>())
        {
            var text = new System.Text.StringBuilder();
            foreach (OpenXmlElement child in run.Elements())
            {
                if (child is Text textElement && !string.IsNullOrEmpty(textElement.Text))
                    text.Append(textElement.Text);
                else if (child is TabChar)
                    text.Append('\t');
            }

            if (text.Length == 0)
                continue;

            runs.Add(BuildRun(run, text.ToString()));
        }

        return runs;
    }

    /// <summary>
    /// Maps one <c>w:r</c>'s <c>w:rPr</c> onto a model run: the same readings the
    /// paragraph-level extraction makes, applied per span instead of across it.
    /// </summary>
    private static WordRun BuildRun(Run run, string text)
    {
        var wordRun = new WordRun(text);
        if (run.RunProperties is not RunProperties rPr)
            return wordRun;

        // A flag element's value reads as stated when it is absent (presence means
        // true) and as false when it carries an off value — w:b w:val="0" is Word's
        // way of saying "not bold here", which must not inherit the paragraph's.
        wordRun.Bold = ReadOnOff(rPr.Bold);
        wordRun.Italic = ReadOnOff(rPr.Italic);
        wordRun.Strike = ReadOnOff(rPr.Strike);

        if (rPr.Underline is Underline underline)
        {
            switch (underline.Val?.ToString())
            {
                case null or "single":
                    wordRun.Underline = true;
                    break;
                case "none":
                    wordRun.Underline = false;
                    wordRun.UnderlineStyle = WordUnderline.None;
                    break;
                default:
                    wordRun.Underline = true;
                    wordRun.UnderlineStyle = ParseUnderline(underline.Val!.ToString()!);
                    break;
            }
        }

        if (rPr.FontSize is FontSize fontSizeElem &&
            fontSizeElem.Val != null &&
            int.TryParse(fontSizeElem.Val.ToString(), out var halfPoints))
            wordRun.FontSize = halfPoints / 2.0;

        if (rPr.RunFonts is RunFonts runFonts && runFonts.Ascii != null)
            wordRun.FontName = runFonts.Ascii.ToString();

        // A run colour: "auto" and an unparseable triplet mean "the document's text
        // colour", which the renderer already answers with black — stated as null.
        var colorHex = rPr.Color?.Val?.ToString()?.TrimStart('#');
        if (colorHex is { Length: 6 } &&
            long.TryParse(colorHex, System.Globalization.NumberStyles.HexNumber,
                System.Globalization.CultureInfo.InvariantCulture, out _))
            wordRun.Color = WordColor.FromHex(colorHex);

        if (rPr.Highlight?.Val?.ToString() is string highlightName)
            wordRun.Highlight = ParseHighlight(highlightName);

        if (rPr.VerticalTextAlignment?.Val?.ToString() is string align)
            wordRun.VerticalText = align switch
            {
                "subscript" => WordVerticalTextAlignment.Subscript,
                "superscript" => WordVerticalTextAlignment.Superscript,
                _ => null,
            };

        // rPr w:spacing is character spacing in twentieths of a point.
        if (rPr.Spacing?.Val is { Value: int spacingTwips })
            wordRun.CharacterSpacing = spacingTwips / 20.0;

        wordRun.AllCaps = ReadOnOff(rPr.Caps);
        wordRun.SmallCaps = ReadOnOff(rPr.SmallCaps);
        wordRun.DoubleStrike = ReadOnOff(rPr.DoubleStrike);
        wordRun.Emboss = ReadOnOff(rPr.Emboss);
        wordRun.Imprint = ReadOnOff(rPr.Imprint);
        wordRun.Hidden = ReadOnOff(rPr.Vanish);
        wordRun.WebHidden = ReadOnOff(rPr.WebHidden);
        wordRun.NoProof = ReadOnOff(rPr.NoProof);
        wordRun.Outline = ReadOnOff(rPr.Outline);
        wordRun.Shadow = ReadOnOff(rPr.Shadow);
        wordRun.RightToLeft = ReadOnOff(rPr.RightToLeftText);
        wordRun.ComplexScript = ReadOnOff(rPr.ComplexScript);
        wordRun.SpecVanish = ReadOnOff(rPr.SpecVanish);
        wordRun.SnapToGrid = ReadOnOff(rPr.SnapToGrid);

        return wordRun;
    }

    /// <summary>
    /// Reads an on/off flag element (<c>w:b</c>, <c>w:i</c>, …): absent means the run
    /// did not say (null), an off value means false, anything else — including bare
    /// presence — means true.
    /// </summary>
    private static bool? ReadOnOff(OpenXmlElement? element)
    {
        if (element is null)
            return null;

        string? val = null;
        foreach (OpenXmlAttribute attribute in element.GetAttributes())
        {
            if (attribute.LocalName == "val")
            {
                val = attribute.Value;
                break;
            }
        }

        return val is "0" or "false" or "off" ? false : true;
    }

    #endregion

    #region Table Parsing

    /// <summary>
    /// Maps an OOXML border value onto the model's, or <see langword="null"/> when it is
    /// not one this library knows.
    /// </summary>
    private static WordBorder? ParseBorderStyle(string? value) => value switch
    {
        "single" => WordBorder.Single,
        "double" => WordBorder.Double,
        "dashSmallGap" => WordBorder.Dashed,
        "dotDash" => WordBorder.Dotted,
        "thick" => WordBorder.Thick,
        _ => null,
    };

    /// <summary>
    /// Reads a border colour, falling back to black when it is not a hex triplet.
    /// </summary>
    /// <remarks>
    /// Word writes <c>w:color="auto"</c> on borders it did not colour. Parsing that as a
    /// hex colour would throw, and the throw would cost the whole table — the load is
    /// best-effort per element, so an unparseable colour must not take the content with it.
    /// </remarks>
    private static WordColor ReadBorderColour(string? value)
    {
        var hex = value?.TrimStart('#');
        return hex is { Length: 6 } &&
               long.TryParse(hex, System.Globalization.NumberStyles.HexNumber,
                   System.Globalization.CultureInfo.InvariantCulture, out _)
            ? WordColor.FromHex(hex!)
            : WordColor.Black;
    }

    /// <summary>
    /// Extracts a table from OOXML, producing WordTable with rows, cells, and metadata.
    /// </summary>
    private static void ExtractTable(WordDocument target, Table table)
    {
        var wordTable = new WordTable();

        // Get table properties for border/shading info.
        var tblProps = table.Descendants<TableProperties>().FirstOrDefault();
        if (tblProps != null)
        {
            // Border detection via TableBorders child — read side by side, because a
            // table can name one side at a time and reading only the top would report a
            // bottom-only rule as an unbordered table.
            var tblBorders = tblProps.Descendants<TableBorders>().FirstOrDefault();
            if (tblBorders != null)
            {
                (WordBorderSide, BorderType?)[] sides =
                [
                    (WordBorderSide.Top, tblBorders.TopBorder),
                    (WordBorderSide.Left, tblBorders.LeftBorder),
                    (WordBorderSide.Bottom, tblBorders.BottomBorder),
                    (WordBorderSide.Right, tblBorders.RightBorder),
                    (WordBorderSide.InsideHorizontal, tblBorders.InsideHorizontalBorder),
                    (WordBorderSide.InsideVertical, tblBorders.InsideVerticalBorder),
                ];

                foreach (var (side, border) in sides)
                {
                    if (border is null) continue;

                    var style = ParseBorderStyle(border.Val?.ToString());
                    if (style is null) continue;

                    wordTable.BorderSides[side] = new SideBorder(
                        style.Value, ReadBorderColour(border.Color?.ToString()));
                }
            }

            // Repeat header detection. <w:tblHeader/> lives on the first row's
            // <w:trPr>, a descendant of the table but not of the table-level <w:tblPr>.
            if (table.Descendants<DocumentFormat.OpenXml.Wordprocessing.TableHeader>().Any())
                wordTable.HasRepeatHeader = true;

            // Table style — the name <w:tblStyle> references.
            if (tblProps.TableStyle?.Val is { } styleName && !string.IsNullOrEmpty(styleName.Value))
                wordTable.StyleName = styleName.Value;

            // Table alignment — <w:jc> in the table's properties.
            if (tblProps.TableJustification?.Val?.ToString() is string jc)
                wordTable.Alignment = jc switch
                {
                    "center" => WordTableAlignment.Center,
                    "right" => WordTableAlignment.Right,
                    _ => WordTableAlignment.Left,
                };

            // Autofit — <w:tblLayout>. "autofit" reads true, "fixed" reads false;
            // an absent element leaves Autofit null (the table did not say).
            if (tblProps.TableLayout?.Type?.ToString() is string layout)
                wordTable.Autofit = layout == "autofit";

            // Cell margins — per side, in points. A table that states no side
            // keeps a null CellMargins rather than an empty one: "unset" and
            // "zero on every side" are different answers.
            if (tblProps.TableCellMarginDefault is { } cellMar)
            {
                var margins = new WordCellMargins
                {
                    Top    = ReadMarginPoints(cellMar.TopMargin?.Width?.ToString()),
                    Bottom = ReadMarginPoints(cellMar.BottomMargin?.Width?.ToString()),
                    Left   = ReadMarginPoints(cellMar.TableCellLeftMargin?.Width?.ToString()),
                    Right  = ReadMarginPoints(cellMar.TableCellRightMargin?.Width?.ToString()),
                };

                if (margins.Top.HasValue || margins.Bottom.HasValue || margins.Left.HasValue || margins.Right.HasValue)
                    wordTable.CellMargins = margins;
            }
        }

        // Column widths from table grid — read whether or not the table carries
        // properties: a grid states the columns on its own, and a table with no
        // w:tblPr still has a grid the layout must honour.
        var tableGrid = table.Descendants<TableGrid>().FirstOrDefault();
        if (tableGrid != null)
        {
            var widths = new List<double>();
            foreach (GridColumn gridColumn in tableGrid.Elements<GridColumn>())
                if (int.TryParse(gridColumn.Width?.ToString(), out var w))
                    widths.Add(w / 20.0); // twips → points
            if (widths.Count > 0)
                wordTable.ColumnWidths(widths.ToArray());
        }

        var rows = table.Elements<TableRow>().ToList();
        if (rows.Count == 0)
        {
            target.AddElement(wordTable);
            return;
        }

        // Determine max columns across all rows for padding.
        var maxCols = 0;
        foreach (var row in rows)
        {
            var colCount = row.Elements<TableCell>().Count();
            if (colCount > maxCols) maxCols = colCount;
        }

        // Extract each row's cells, recording the vertical-merge state and the
        // grid column each cell starts at, so a restart can be paired with the
        // continuations below it. The scan is deliberately as coarse as the
        // shading scan below it — best-effort per element, not per schema.
        var rowData = new List<RowData>();
        foreach (TableRow row in rows)
        {
            var cellsData = new List<CellData>();
            var gridColumn = 0;

            foreach (TableCell cell in row.Elements<TableCell>())
            {
                var textBuilder = new System.Text.StringBuilder();
                string? shading = null;
                string? borderColor = null;

                // Extract cell shading. The serializer may emit several <w:tcPr> per
                // cell, so scan all Shading descendants rather than the first tcPr only.
                var shadingEl = cell.Descendants<Shading>().FirstOrDefault();
                if (shadingEl != null)
                {
                    shading = shadingEl.Fill?.ToString();
                    if (!string.IsNullOrEmpty(shadingEl.Val?.ToString()))
                        borderColor = shadingEl.Val.ToString();
                }

                // The cell's paragraphs, kept as paragraphs: a cell carrying three
                // lines is three lines, not one run of concatenated text — the
                // structure and the per-run formatting both survive the load.
                var paragraphs = cell.Elements<Paragraph>().Select(BuildParagraph).ToList();

                foreach (Paragraph cellPara in cell.Elements<Paragraph>())
                    foreach (Run run in cellPara.Elements<Run>())
                        foreach (Text textEl in run.Elements<Text>())
                            if (!string.IsNullOrEmpty(textEl.Text))
                                textBuilder.Append(textEl.Text);

                var borders = ReadCellBorders(cell);

                var merge = cell.Descendants<VerticalMerge>().FirstOrDefault();
                var mergeState = merge is null
                    ? CellMergeState.None
                    : merge.Val?.ToString() == "restart"
                        ? CellMergeState.Restart
                        : CellMergeState.Continue;

                var span = cell.Descendants<GridSpan>().FirstOrDefault()?.Val?.Value ?? 1;

                // The cell's own width, in points — w:tcW carries it in twips.
                double? width = null;
                if (int.TryParse(cell.Descendants<TableCellWidth>().FirstOrDefault()?.Width?.ToString(), out var widthTwips))
                    width = widthTwips / 20.0;

                cellsData.Add(new CellData(textBuilder.ToString(), shading, borderColor, mergeState, gridColumn, width, paragraphs, borders)
                {
                    // The span the cell states: a spanned cell is one cell across the
                    // columns it names, and the layout and the re-save both need it.
                    ColSpan = Math.Max(1, span),
                });
                gridColumn += Math.Max(1, span);
            }

            // Pad short rows to the grid's column count — not to the widest row's
            // cell count: a row whose one cell spans two columns already covers the
            // grid, and a padded cell there would push the row past the grid and
            // make the layout split the table into one column too many.
            while (gridColumn < maxCols)
            {
                cellsData.Add(new CellData(string.Empty, null, null, CellMergeState.None, gridColumn, null, [], NoBorders));
                gridColumn++;
            }

            // The row's minimum height, read back in points. Scoped to this
            // row's own w:trPr so a nested table's heights cannot leak in.
            var heightTwips = row.Elements<TableRowProperties>().FirstOrDefault()
                ?.Descendants<TableRowHeight>().FirstOrDefault()?.Val?.Value;

            rowData.Add(new RowData(cellsData, heightTwips is uint height ? height / 20.0 : null));
        }

        // Pair each restart with the continuations below it in the same column:
        // the span is one plus however many consecutive rows continue it.
        for (var r = 0; r < rowData.Count; r++)
        {
            foreach (var cell in rowData[r].Cells)
            {
                if (cell.Merge != CellMergeState.Restart)
                    continue;

                var span = 1;
                for (var below = r + 1; below < rowData.Count; below++)
                {
                    var next = rowData[below].Cells
                        .FirstOrDefault(c => c.GridColumn == cell.GridColumn);
                    if (next is { Merge: CellMergeState.Continue })
                        span++;
                    else
                        break;
                }

                cell.RowSpan = span;
            }
        }

        foreach (var (cells, height) in rowData)
        {
            var wordRow = new WordRow(cells.Select(c =>
            {
                var wordCell = new WordCell(c.Text)
                {
                    ShadeColor = c.Shading != null ? WordColor.FromHex(c.Shading) : null,
                    RowSpan = c.RowSpan,
                    ColSpan = c.ColSpan,
                    Width = c.Width,
                };

                foreach (var paragraph in c.Paragraphs)
                    wordCell.Elements.Add(paragraph);

                foreach (var (side, border) in c.Borders)
                    wordCell.BorderSides[side] = border;

                return wordCell;
            }));
            wordRow.RowHeight = height;
            wordTable.Rows.Add(wordRow);
        }

        target.AddElement(wordTable);
    }

    /// <summary>The empty border map a padded cell carries — a padded cell names no side.</summary>
    private static readonly IReadOnlyDictionary<WordBorderSide, SideBorder> NoBorders =
        new Dictionary<WordBorderSide, SideBorder>();

    /// <summary>
    /// Reads the cell's own <c>w:tcBorders</c>: the four edges, each as the style and
    /// colour it states. A side stated <c>nil</c> or <c>none</c> is an explicit clear —
    /// recorded as <see cref="WordBorder.None"/> so it outranks any table-level line —
    /// and a side the cell does not name is left to fall back.
    /// </summary>
    private static IReadOnlyDictionary<WordBorderSide, SideBorder> ReadCellBorders(TableCell cell)
    {
        var borders = new Dictionary<WordBorderSide, SideBorder>();

        var tcBorders = cell.Descendants<TableCellBorders>().FirstOrDefault();
        if (tcBorders is null)
            return borders;

        (WordBorderSide, BorderType?)[] sides =
        [
            (WordBorderSide.Top, tcBorders.TopBorder),
            (WordBorderSide.Left, tcBorders.LeftBorder),
            (WordBorderSide.Bottom, tcBorders.BottomBorder),
            (WordBorderSide.Right, tcBorders.RightBorder),
        ];

        foreach (var (side, border) in sides)
        {
            if (border is null)
                continue;

            var val = border.Val?.ToString();
            if (val is "nil" or "none")
            {
                borders[side] = new SideBorder(WordBorder.None, null);
                continue;
            }

            var style = ParseBorderStyle(val);
            if (style is null)
                continue;

            borders[side] = new SideBorder(style.Value, ReadBorderColour(border.Color?.ToString()));
        }

        return borders;
    }

    /// <summary>What one <c>w:tc</c> carries, before it becomes a model cell.</summary>
    private sealed record CellData(
        string Text,
        string? Shading,
        string? BorderColor,
        CellMergeState Merge,
        int GridColumn,
        double? Width,
        IList<WordParagraph> Paragraphs,
        IReadOnlyDictionary<WordBorderSide, SideBorder> Borders)
    {
        /// <summary>How many rows the cell spans, paired from its restart and continuations.</summary>
        public int RowSpan { get; set; } = 1;

        /// <summary>How many columns the cell spans, read from its <c>w:gridSpan</c>.</summary>
        public int ColSpan { get; set; } = 1;
    }

    /// <summary>One extracted row: its cells and the row's minimum height in points.</summary>
    private sealed record RowData(IList<CellData> Cells, double? Height);

    /// <summary>The vertical-merge state of one <c>w:tc</c>.</summary>
    private enum CellMergeState
    {
        None,
        Restart,
        Continue,
    }

    /// <summary>
    /// Reads a margin width carried in twips into points, or <see langword="null"/>
    /// when the side is absent or unparseable.
    /// </summary>
    private static double? ReadMarginPoints(string? twips)
        => int.TryParse(twips, out var value) ? value / 20.0 : null;

    /// <summary>
    /// Reads the final body-level <c>w:sectPr</c>'s page size and margins into the
    /// model, in points (twips / 20). A document that states no geometry leaves the
    /// model's nulls untouched, and the renderers answer with their own defaults.
    /// </summary>
    private static void ExtractPageSetup(WordDocument target, MainDocumentPart mainPart)
    {
        var sectPr = mainPart.Document?.Body?.Elements<SectionProperties>().LastOrDefault();
        if (sectPr is null)
            return;

        var model = target.Model;

        var pgSz = sectPr.GetFirstChild<PageSize>();
        if (pgSz is not null)
        {
            model.PageWidthPt = ReadMarginPoints(pgSz.Width?.ToString());
            model.PageHeightPt = ReadMarginPoints(pgSz.Height?.ToString());
        }

        var pgMar = sectPr.GetFirstChild<PageMargin>();
        if (pgMar is not null)
        {
            model.MarginTopPt = ReadMarginPoints(pgMar.Top?.ToString());
            model.MarginBottomPt = ReadMarginPoints(pgMar.Bottom?.ToString());
            model.MarginLeftPt = ReadMarginPoints(pgMar.Left?.ToString());
            model.MarginRightPt = ReadMarginPoints(pgMar.Right?.ToString());
        }
    }

    #endregion
}
