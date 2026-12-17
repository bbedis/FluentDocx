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

        // The package bytes are read twice — once raw, for the parts the typed model
        // does not represent, and once through the SDK for the body. A caller stream
        // may be forward-only, so copy to a seekable buffer first; the SDK then parses
        // the same bytes it always did.
        using var package = new MemoryStream();
        source.CopyTo(package);
        package.Position = 0;

        // Capture the source's own package parts verbatim (fidelity round trip): the
        // layers the typed model cannot carry — styles, settings, theme, font table,
        // web settings — travel as raw bytes and go back on save.
        CapturePackageParts(target.Model, package);

        package.Position = 0;
        using var doc = WordprocessingDocument.Open(package, false);

        // The package's core properties go into the model so they round-trip on
        // save. Load used to drop them — ExtractProperties existed and was tested,
        // but Load never called it, so a loaded document came back with empty metadata.
        try { ReadPackageProperties(target.Model.Properties, doc); }
        catch (Exception ex) { target.Model.LoadIssues.Add($"properties: {ex.Message}"); }

        var mainPart = doc.MainDocumentPart;
        if (mainPart?.Document?.Body == null)
            return;

        // Extract numbering definitions to detect bullet/numbered paragraphs.
        var numbering = ExtractNumberingInfo(doc);

        // The layers Word puts under a paragraph's own w:pPr: the document defaults and
        // the style chain. A document that states its lists and spacing only in styles
        // and defaults — a CV generated against python-docx's List Bullet — would load
        // as plain, crammed paragraphs without these.
        var inheritance = StyleInheritance.FromStyles(mainPart.StyleDefinitionsPart?.Styles);

        // The package's own docDefaults travel with the model. The serializer would
        // otherwise re-save the document under Word's template defaults, and a source
        // whose w:pPrDefault is empty would come back carrying spacing it never stated.
        try { target.Model.Defaults = ReadDocumentDefaults(mainPart.StyleDefinitionsPart?.Styles); }
        catch (Exception ex) { target.Model.LoadIssues.Add($"defaults: {ex.Message}"); }

        // Resolve note text once per load so a w:footnoteReference / w:endnoteReference
        // in the body can be turned back into a model element.
        var notes = ExtractNoteTexts(doc);

        // Same for comments, which live in their own part.
        var comments = ExtractComments(doc);

        // Page geometry (v7 Phase G): the last body-level sectPr carries the page size
        // and margins. Loaded into the model so a renderer can honour them; absent
        // elements leave the model's nulls in place — "unset" stays "unset".
        try { ExtractPageSetup(target, mainPart); }
        catch (Exception ex) { target.Model.LoadIssues.Add($"page setup: {ex.Message}"); }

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
                        // A paragraph whose entire content is links reads back as
                        // WordHyperlink elements — the shape the serializer emits. A
                        // paragraph that interleaves links with text of its own keeps
                        // them all in one paragraph: the link runs carry their URL as
                        // WordRun.HyperlinkUrl, the way Word wrote them — detaching the
                        // links would reorder the text and drop the paragraph's own
                        // formatting with it.
                        if (paragraph.Elements<Hyperlink>().Any() && !paragraph.Elements<Run>().Any())
                            ExtractHyperlinks(target, paragraph, mainPart);
                        else
                        {
                            // The numbering id may sit on the paragraph or on any style in
                            // its chain — Word resolves it the same way for both.
                            var numId = inheritance.NumberingIdFor(paragraph);
                            if (numId is int bulletId && numbering.Bullets.Contains(bulletId))
                                ExtractListParagraph(target, paragraph, isNumbered: false, mainPart, inheritance, numbering);
                            else if (numId is int numberId && numbering.Numbered.Contains(numberId))
                                ExtractListParagraph(target, paragraph, isNumbered: true, mainPart, inheritance, numbering);
                            else
                                ExtractParagraph(target, paragraph, mainPart, notes, comments, inheritance);
                        }
                        break;

                    case Table table:
                        ExtractTable(target, table, mainPart, inheritance);
                        break;

                    case SdtBlock sdt:
                        ExtractContentControl(target, sdt);
                        break;
                }
            }
            catch (Exception ex) { target.Model.LoadIssues.Add($"body/{element.LocalName}: {ex.Message}"); }
        }

        // Named styles last: the body has to be read first for the references to
        // collect, and a document whose styles part is unreadable still loads — the
        // paragraphs keep whatever the runs state directly.
        try { RegisterReferencedStyles(target, doc); }
        catch (Exception ex) { target.Model.LoadIssues.Add($"styles: {ex.Message}"); }
    }

    /// <summary>
    /// Captures the source package's parts that the typed model does not represent —
    /// styles, settings, theme, font table, web settings — as raw bytes on the model,
    /// keyed by part name, so a save writes them back verbatim instead of FluentDocx's
    /// rebuilt layers. Read straight from the package's zip entries: the bytes are the
    /// source's, untouched by the SDK's parse.
    /// </summary>
    /// <remarks>
    /// Best-effort by design: a package that cannot be opened as a zip still loads
    /// through the SDK — it simply carries no preserved parts, exactly as before.
    /// </remarks>
    private static void CapturePackageParts(DocumentModel model, Stream package)
    {
        try
        {
            // leaveOpen: the package stream is read again through the SDK after this,
            // so disposing the zip must not close it.
            using var zip = new System.IO.Compression.ZipArchive(
                package, System.IO.Compression.ZipArchiveMode.Read, leaveOpen: true);
            foreach (var entry in zip.Entries)
            {
                var key = CanonicalPartKey(entry.FullName);
                if (key is null)
                    continue;

                using var entryStream = entry.Open();
                using var buffer = new MemoryStream();
                entryStream.CopyTo(buffer);
                model.PreservePart(key, buffer.ToArray());
            }
        }
        catch (Exception ex)
        {
            model.LoadIssues.Add($"package: {ex.Message}");
        }
    }

    /// <summary>
    /// Maps a zip entry's full name to the model's preservation key, or <see langword="null"/>
    /// for a part the round trip does not preserve. The theme part is normalised to one key
    /// whatever its file is named (<c>word/theme/theme1.xml</c> and friends), since the
    /// serializer writes it back through the typed <c>ThemePart</c> at the standard location.
    /// </summary>
    private static string? CanonicalPartKey(string entryFullName)
    {
        var name = entryFullName.TrimStart('/');
        return name switch
        {
            "word/styles.xml" => "word/styles.xml",
            "word/settings.xml" => "word/settings.xml",
            "word/fontTable.xml" => "word/fontTable.xml",
            "word/webSettings.xml" => "word/webSettings.xml",
            "word/numbering.xml" => "word/numbering.xml",
            _ when name.StartsWith("word/theme/", StringComparison.Ordinal) => "word/theme.xml",
            _ => null,
        };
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

                var styleColor = runProperties.Color?.Val?.ToString();
                if (IsHexColor(styleColor))
                    wordStyle.Color = WordColor.FromHex(styleColor!);
            }

            target.Model.DefineStyle(wordStyle);
        }
    }

    /// <summary>
    /// Reads the package's <c>w:docDefaults</c> into the model: the paragraph spacing
    /// and the run size every paragraph and run inherits before its own properties are
    /// read. A package with a styles part always answers — a styles part without a
    /// <c>w:docDefaults</c> states no defaults, which is a different answer from a
    /// model that was never loaded.
    /// </summary>
    /// <param name="styles">The package's styles part content, or null.</param>
    /// <returns>The defaults, or null when the package carries no styles part.</returns>
    private static DocumentDefaults? ReadDocumentDefaults(Styles? styles)
    {
        if (styles is null)
            return null;

        var defaults = styles.Elements<DocDefaults>().FirstOrDefault();
        if (defaults is null)
            return new DocumentDefaults(null, null, null, null, null);

        var spacing = StyleInheritance.ReadSpacing(
            defaults.ParagraphPropertiesDefault?.ParagraphPropertiesBaseStyle?.SpacingBetweenLines);

        // w:sz is carried in half-points, the same unit the runs state.
        double? fontSize = null;
        if (defaults.RunPropertiesDefault?.RunPropertiesBaseStyle?.FontSize?.Val is { } size &&
            int.TryParse(size.ToString(), out var halfPoints))
            fontSize = halfPoints / 2.0;

        return new DocumentDefaults(
            spacing.SpacingBefore,
            spacing.SpacingAfter,
            spacing.LineSpacing,
            spacing.LineSpacingRule,
            fontSize);
    }

    /// <summary>
    /// Turns the <c>w:hyperlink</c> elements a link-only paragraph carries back into
    /// <see cref="WordHyperlink"/> model elements: the text comes from the runs
    /// inside the link, the URL from the relationship its <c>r:id</c> names.
    /// </summary>
    /// <remarks>
    /// <para>
    /// This is the read side of the round-trip the loader's docstring already
    /// promised. The serializer emits a hyperlink as a paragraph whose only
    /// content is the link, so the common case is one link per paragraph. A
    /// paragraph that interleaves links with text of its own never reaches here —
    /// the router keeps it as one paragraph whose link runs state their URL.
    /// </para>
    /// <para>
    /// A relationship that cannot be resolved — no <c>r:id</c>, or one that is
    /// not external — loses the link but not the text: the text is recovered as
    /// an ordinary paragraph rather than dropped.
    /// </para>
    /// </remarks>
    private static void ExtractHyperlinks(WordDocument target, Paragraph paragraph, MainDocumentPart mainPart)
    {
        foreach (Hyperlink hyperlink in paragraph.Elements<Hyperlink>())
        {
            var text = string.Concat(hyperlink.Descendants<Text>().Select(t => t.Text));
            var url = ResolveLinkUrl(mainPart, hyperlink);

            if (url is not null)
                target.AddElement(new WordHyperlink(text, url));
            else
                target.AddElement(new WordParagraph(text));
        }
    }

    /// <summary>
    /// Resolves a <c>w:hyperlink</c>'s target URL through the relationship its
    /// <c>r:id</c> names, or <see langword="null"/> when it names none or the
    /// part carries nothing by that id.
    /// </summary>
    /// <remarks>
    /// The SDK keeps the two shapes of external target in separate collections:
    /// a Word document's links are <see cref="HyperlinkRelationship"/>s, read
    /// through <see cref="MainDocumentPart.HyperlinkRelationships"/>, while a
    /// relationship this library wrote with
    /// <see cref="OpenXmlPart.AddExternalRelationship(string, Uri, string)"/>
    /// is read through <c>GetExternalRelationship</c> — which throws for an id
    /// it does not carry, so the lookup swallows that and yields null. Searching
    /// only the second collection is what made every link in a real document
    /// degrade to plain text.
    /// </remarks>
    private static string? ResolveLinkUrl(MainDocumentPart? mainPart, Hyperlink hyperlink)
    {
        if (mainPart is null || hyperlink.Id?.Value is not string id)
            return null;

        foreach (HyperlinkRelationship relationship in mainPart.HyperlinkRelationships)
            if (relationship.Id == id)
                return relationship.Uri?.ToString();

        try { return mainPart.GetExternalRelationship(id)?.Uri?.ToString(); }
        catch (KeyNotFoundException) { return null; }
    }

    /// <summary>
    /// Every <c>w:r</c> the paragraph carries, in document order: its direct runs
    /// and the runs inside its <c>w:hyperlink</c> elements alike, each paired with
    /// the URL of the link it sits in — <see langword="null"/> for a run outside
    /// any link. Word interleaves links with text inside one paragraph, and the
    /// model reads that order back through <see cref="WordRun.HyperlinkUrl"/>
    /// rather than detaching the links into elements of their own.
    /// </summary>
    private static IEnumerable<(Run Run, string? Url)> OrderedRuns(Paragraph paragraph, MainDocumentPart? mainPart)
    {
        foreach (OpenXmlElement child in paragraph.ChildElements)
        {
            switch (child)
            {
                case Run run:
                    yield return (run, null);
                    break;

                case Hyperlink hyperlink:
                    var url = ResolveLinkUrl(mainPart, hyperlink);
                    foreach (Run linked in hyperlink.Elements<Run>())
                        yield return (linked, url);
                    break;
            }
        }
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
        var props = new WordProperties();
        ReadPackageProperties(props, doc);
        return props;
    }

    /// <summary>
    /// Reads the package's core properties into <paramref name="props"/>. Shared by
    /// <see cref="ExtractProperties"/> and <see cref="Load"/> so a loaded document
    /// carries its metadata into the model — Load used to drop it entirely.
    /// </summary>
    private static void ReadPackageProperties(WordProperties props, WordprocessingDocument doc)
    {
        var pp = doc.PackageProperties;
        props.Author = pp.Creator;
        props.Title = pp.Title;
        props.Subject = pp.Subject;
        // Keywords reads back from the OPC keywords field it was written to.
        // It used to read from Description, which the serializer never wrote
        // to — an asymmetry that lost keywords on every round-trip and would
        // collide with the Comments field below.
        props.Keywords = pp.Keywords;
        props.Comments = pp.Description;
        props.Category = pp.Category;
        props.LastModifiedBy = pp.LastModifiedBy;
        props.Revision = pp.Revision;
        props.Version = pp.Version;
        props.Created = pp.Created as DateTime?;
        props.Modified = pp.Modified as DateTime?;
    }

    #region Numbering Info

    /// <summary>
    /// Extracts bullet and numbered numId mappings from numbering definitions.
    /// Returns a tuple of (bulletNumIds, numberedNumIds).
    /// </summary>
    /// <summary>
    /// What the numbering part states: which numIds are bullets or numbered lists, the
    /// indent each level gives its items — the left and hanging indent in points,
    /// keyed by (numId, level) — and the marker each level states in <c>w:lvlText</c>
    /// with the family its run properties name. A list that states no indent is absent
    /// from the indent map; a level that states no marker is absent from the marker map.
    /// </summary>
    private sealed record NumberingInfo(
        HashSet<int> Bullets,
        HashSet<int> Numbered,
        Dictionary<(int NumId, int Ilvl), (double Left, double Hanging)> Indents,
        Dictionary<(int NumId, int Ilvl), (string Glyph, string? Font)> Markers);

    private static NumberingInfo ExtractNumberingInfo(WordprocessingDocument doc)
    {
        var bullets = new HashSet<int>();
        var numbered = new HashSet<int>();
        var indents = new Dictionary<(int, int), (double, double)>();
        var markers = new Dictionary<(int, int), (string, string?)>();
        var numberingPart = doc.MainDocumentPart?.NumberingDefinitionsPart;
        if (numberingPart?.Numbering == null) return new NumberingInfo(bullets, numbered, indents, markers);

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
        if (root == null) return new NumberingInfo(bullets, numbered, indents, markers);
        var w = root.Name.Namespace;

        // abstractNumId -> numFmt value, the indent each level's w:pPr/w:ind states,
        // and the marker each level's w:lvlText states with its run properties' family.
        var fmtByAbstract = new Dictionary<string, string>();
        var lvlIndents = new Dictionary<string, Dictionary<int, (int, int)>>();
        var lvlMarkers = new Dictionary<string, Dictionary<int, (string, string?)>>();
        foreach (var an in root.Elements(w + "abstractNum"))
        {
            var id = an.Attribute(w + "abstractNumId")?.Value;
            if (id == null) continue;

            var fmt = an.Descendants(w + "numFmt").FirstOrDefault()?.Attribute(w + "val")?.Value;
            if (fmt != null)
                fmtByAbstract[id] = fmt;

            var perLvl = new Dictionary<int, (int, int)>();
            var perLvlMarkers = new Dictionary<int, (string, string?)>();
            foreach (var lvl in an.Elements(w + "lvl"))
            {
                if (lvl.Attribute(w + "ilvl")?.Value == null ||
                    !int.TryParse(lvl.Attribute(w + "ilvl")!.Value, out var level))
                    continue;

                // w:lvlText states the marker character; w:rPr/w:rFonts the family it
                // stands in. A level states one without the other — a bullet level often
                // states no indent — so each is read on its own.
                var glyph = lvl.Element(w + "lvlText")?.Attribute(w + "val")?.Value;
                if (!string.IsNullOrEmpty(glyph))
                {
                    var rFonts = lvl.Element(w + "rPr")?.Element(w + "rFonts");
                    var font = rFonts?.Attribute(w + "ascii")?.Value
                            ?? rFonts?.Attribute(w + "hAnsi")?.Value;
                    perLvlMarkers[level] = (glyph, string.IsNullOrEmpty(font) ? null : font);
                }

                var ind = lvl.Element(w + "pPr")?.Element(w + "ind");
                if (ind == null) continue;

                // w:hanging states the hanging indent; a level that states no ind, or
                // states firstLine instead, leaves the level out of the map.
                if (int.TryParse(ind.Attribute(w + "left")?.Value, out var left) &&
                    int.TryParse(ind.Attribute(w + "hanging")?.Value, out var hanging))
                    perLvl[level] = (left, hanging);
            }

            if (perLvl.Count > 0)
                lvlIndents[id] = perLvl;
            if (perLvlMarkers.Count > 0)
                lvlMarkers[id] = perLvlMarkers;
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

            if (lvlIndents.TryGetValue(absId, out var perLvl))
                foreach (var (level, indent) in perLvl)
                    indents[(numId, level)] = (indent.Item1 / 20.0, indent.Item2 / 20.0);

            if (lvlMarkers.TryGetValue(absId, out var perLvlMarkers))
                foreach (var (level, marker) in perLvlMarkers)
                    markers[(numId, level)] = marker;
        }

        return new NumberingInfo(bullets, numbered, indents, markers);
    }

/// <summary>
/// The paragraph properties a <c>w:p</c> inherits before its own <c>w:pPr</c> is read:
/// the document defaults' statement and the named style chain's, merged the way Word
/// merges them — docDefaults ← style chain (each <c>w:basedOn</c> layer overriding the
/// one below it). A paragraph states its numbering and spacing in any of the three
/// layers; reading only the direct one loses a document that states them in styles and
/// defaults — the CV generated against python-docx's List Bullet loads as plain, crammed
/// paragraphs without this.
/// </summary>
internal sealed class StyleInheritance
{
    /// <summary>What one layer states; a null field means the layer is silent.</summary>
    internal readonly record struct Stated(
        double? SpacingBefore,
        double? SpacingAfter,
        double? LineSpacing,
        WordLineSpacingRule? LineSpacingRule,
        int? NumberingId,
        double? FontSize,
        string? FontName);

    private static readonly Stated Silent =
        new(null, null, null, null, null, null, null);

    private readonly Stated _docDefaults;
    private readonly Dictionary<string, (string? BasedOn, Stated Stated)> _styles =
        new(StringComparer.Ordinal);

    private StyleInheritance(Stated docDefaults) => _docDefaults = docDefaults;

    /// <summary>
    /// Reads the styles part into the two inherited layers. An absent or unreadable
    /// part yields silence — the paragraph then answers only from its own <c>w:pPr</c>.
    /// </summary>
    /// <param name="styles">The package's styles part content, or null.</param>
    /// <returns>The inheritance layers.</returns>
    public static StyleInheritance FromStyles(Styles? styles)
    {
        if (styles is null)
            return new StyleInheritance(Silent);

        Stated docDefaults = Silent;
        foreach (var defaults in styles.Elements<DocDefaults>())
        {
            // A package carries at most one docDefaults; the first one read is the one.
            // The run side is read beside the paragraph side: a document states its default
            // size and family under w:rPrDefault, and a paragraph that states none of its
            // own inherits them — which is how a CV's bullets come out at the size Word
            // shows them rather than at the engine's.
            var runProperties = defaults.RunPropertiesDefault?.RunPropertiesBaseStyle;
            var (fontSize, fontName) = ReadFont(runProperties?.FontSize, runProperties?.RunFonts);
            docDefaults = ReadSpacing(defaults.ParagraphPropertiesDefault?.ParagraphPropertiesBaseStyle?
                    .SpacingBetweenLines)
                with { FontSize = fontSize, FontName = fontName };
            break;
        }

        var inheritance = new StyleInheritance(docDefaults);
        foreach (Style style in styles.Elements<Style>())
        {
            // The enum carries its name through ToString, the same reading the
            // spacing rule switch below uses.
            if (style.Type?.ToString() is not string type ||
                !string.Equals(type, "paragraph", StringComparison.OrdinalIgnoreCase))
                continue;

            var styleId = style.StyleId?.Value;
            if (styleId is null)
                continue;

            var (styleFontSize, styleFontName) =
                ReadFont(style.StyleRunProperties?.FontSize, style.StyleRunProperties?.RunFonts);

            var stated = ReadSpacing(style.StyleParagraphProperties?.SpacingBetweenLines)
                with
                {
                    NumberingId = ReadNumberingId(
                        style.StyleParagraphProperties?.NumberingProperties),
                    FontSize = styleFontSize,
                    FontName = styleFontName,
                };

            inheritance._styles[styleId] = (style.BasedOn?.Val?.ToString(), stated);
        }

        return inheritance;
    }

    /// <summary>
    /// Reads <c>w:sz</c> and <c>w:rFonts</c> off one run-properties layer. <c>w:sz</c> is
    /// carried in half-points, the unit the runs state; <c>w:rFonts/@w:ascii</c> names the
    /// family. A layer that states neither is silent and the layer below it answers.
    /// </summary>
    /// <param name="size">The layer's <c>w:sz</c>, or null.</param>
    /// <param name="fonts">The layer's <c>w:rFonts</c>, or null.</param>
    /// <returns>The size in points and the family, either null when unstated.</returns>
    private static (double? FontSize, string? FontName) ReadFont(FontSize? size, RunFonts? fonts)
    {
        double? fontSize = null;
        if (size?.Val is { } val && int.TryParse(val.ToString(), out var halfPoints))
            fontSize = halfPoints / 2.0;

        var fontName = fonts?.Ascii?.ToString();
        return (fontSize, string.IsNullOrEmpty(fontName) ? null : fontName);
    }

    /// <summary>
    /// The numbering id a paragraph resolves to: its own <c>w:numPr</c> first, then the
    /// first layer of its style chain that states one. Null when no layer states one.
    /// </summary>
    /// <param name="paragraph">The body paragraph to resolve.</param>
    /// <returns>The effective numbering id, or null.</returns>
    public int? NumberingIdFor(Paragraph paragraph)
    {
        var pPr = paragraph.ParagraphProperties;
        return ReadNumberingId(pPr?.NumberingProperties)
            ?? For(pPr?.ParagraphStyleId?.Val).NumberingId;
    }

    /// <summary>
    /// The spacing and line spacing a paragraph inherits, its direct <c>w:pPr</c>
    /// overriding whatever the layers state.
    /// </summary>
    /// <param name="paragraph">The body paragraph to resolve.</param>
    /// <returns>The merged statement.</returns>
    public Stated StatedFor(Paragraph paragraph)
    {
        var pPr = paragraph.ParagraphProperties;
        return Merge(For(pPr?.ParagraphStyleId?.Val), ReadSpacing(pPr?.SpacingBetweenLines));
    }

    /// <summary>
    /// The merged docDefaults ← style-chain statement for one style id. The chain walks
    /// <c>w:basedOn</c> upwards and is applied root-first, so a nearer style wins; a
    /// cycle or an unknown id ends the walk without throwing.
    /// </summary>
    /// <param name="styleId">The style the paragraph references, or null.</param>
    /// <returns>The merged statement of every layer below the paragraph.</returns>
    private Stated For(string? styleId)
    {
        var chain = new List<Stated>();
        var seen = new HashSet<string>(StringComparer.Ordinal);

        var cursor = styleId;
        while (cursor is not null && seen.Add(cursor) && _styles.TryGetValue(cursor, out var entry))
        {
            chain.Add(entry.Stated);
            cursor = entry.BasedOn;
        }

        var merged = _docDefaults;
        for (int i = chain.Count - 1; i >= 0; i--)
            merged = Merge(merged, chain[i]);

        return merged;
    }

    /// <summary>Overlays one statement on another: the over layer wins where it speaks.</summary>
    private static Stated Merge(Stated under, Stated over) => new(
        over.SpacingBefore ?? under.SpacingBefore,
        over.SpacingAfter ?? under.SpacingAfter,
        over.LineSpacing ?? under.LineSpacing,
        over.LineSpacingRule ?? under.LineSpacingRule,
        over.NumberingId ?? under.NumberingId,
        over.FontSize ?? under.FontSize,
        over.FontName ?? under.FontName);

    /// <summary>
    /// Reads <c>w:spacing</c> into points: before/after in twentieths, the line value
    /// per its rule — a multiple of single spacing under auto, a height under
    /// exact/atLeast — the same reading the direct <c>w:pPr</c> uses.
    /// </summary>
    /// <param name="spacing">The layer's <c>w:spacing</c>, or null when it states none.</param>
    /// <returns>The statement, silent when the spacing is absent or unreadable.</returns>
    internal static Stated ReadSpacing(SpacingBetweenLines? spacing)
    {
        if (spacing is null)
            return Silent;

        double? before = null;
        double? after = null;
        double? line = null;
        WordLineSpacingRule? rule = null;

        if (spacing.Before is StringValue beforeValue && beforeValue.Value != null &&
            int.TryParse(beforeValue.Value.ToString(), out var beforeTwips))
            before = beforeTwips / 20.0;

        if (spacing.After is StringValue afterValue && afterValue.Value != null &&
            int.TryParse(afterValue.Value.ToString(), out var afterTwips))
            after = afterTwips / 20.0;

        if (spacing.Line is StringValue lineValue && lineValue.Value != null &&
            int.TryParse(lineValue.Value.ToString(), out var lineTwips))
        {
            switch (spacing.LineRule?.ToString())
            {
                case "exact":
                    line = lineTwips / 20.0;
                    rule = WordLineSpacingRule.Exactly;
                    break;
                case "atLeast":
                    line = lineTwips / 20.0;
                    rule = WordLineSpacingRule.AtLeast;
                    break;
                default:
                    line = lineTwips / 240.0;
                    break;
            }
        }

        // A w:spacing layer states no family and no size — those live on the run side —
        // so the font fields stay silent here and the caller overlays them.
        return new Stated(before, after, line, rule, null, null, null);
    }

    /// <summary>Reads <c>w:numPr/w:numId</c> into an id, or null when unreadable.</summary>
    /// <param name="numPr">The layer's numbering properties, or null.</param>
    /// <returns>The stated numbering id, or null.</returns>
    private static int? ReadNumberingId(NumberingProperties? numPr)
    {
        if (numPr?.NumberingId?.Val?.ToString() is string idStr &&
            int.TryParse(idStr, out var id))
            return id;

        return null;
    }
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

    private static void ExtractListParagraph(
        WordDocument target, Paragraph paragraph, bool isNumbered,
        MainDocumentPart? mainPart, StyleInheritance inheritance, NumberingInfo numbering)
    {
        var textBuilder = new System.Text.StringBuilder();
        // The item's text runs over every run the paragraph carries — the runs inside
        // its links included, in document order. A WordListItem is text, so a link
        // inside one contributes its text; the URL has nowhere to live and is left.
        foreach (var (run, _) in OrderedRuns(paragraph, null))
            foreach (OpenXmlElement child in run.Elements())
            {
                if (child is Text textElement)
                    textBuilder.Append(ReadWordText(textElement));
                else if (child is TabChar)
                    textBuilder.Append('\t');
                else if (child is Break)
                    textBuilder.Append('\n');
            }

        // The spacing Word shows a list item with comes from the layers under the
        // paragraph's own w:pPr — the item carries it so a renderer can honour it.
        var stated = inheritance.StatedFor(paragraph);

        var item = new WordListItem(textBuilder.ToString(), isNumbered)
        {
            SpacingBefore = stated.SpacingBefore,
            SpacingAfter = stated.SpacingAfter,
            LineSpacing = stated.LineSpacing,
            LineSpacingRule = stated.LineSpacingRule,
            // What the item's text is written in travels with it: the runs themselves,
            // and the family and size the layers under the paragraph state, which a run
            // that states none of its own inherits. Flattening the item to a string lost
            // both, and a bullet came back in the engine's default face at the engine's
            // default size — tighter than the document it came from.
            InheritedFontName = stated.FontName,
            InheritedFontSize = stated.FontSize,
        };

        // The item's own paragraph mark. A list paragraph whose runs state no size takes
        // its line height from the mark — Word sizes a line by its tallest content and
        // the mark is content — so a mark left unread hands the line to the document's
        // default face at the default size, a different height, and every list line in
        // the document moves with it.
        var itemMark = ReadParagraphMark(paragraph.ParagraphProperties);
        item.MarkFontName = itemMark.FontName;
        item.MarkFontSizePt = itemMark.FontSize;
        item.MarkFontSizeCs = itemMark.FontSizeCs;
        item.MarkLanguage = itemMark.Language;
        // The record's flags are settled, not stated: false means "not bold here",
        // which is the same statement as stating nothing, so it reads back as null.
        item.MarkBold = itemMark.Bold ? true : null;
        item.MarkItalic = itemMark.Italic ? true : null;
        item.MarkColor = itemMark.Color;
        item.MarkUnderline = itemMark.UnderlineStyle
            ?? (itemMark.Underline ? WordUnderline.Single : null);
        item.MarkBoldComplexScript = itemMark.BoldCs ? true : null;
        item.MarkItalicComplexScript = itemMark.ItalicCs ? true : null;

        // The runs are read with the paragraph's own main part so a link inside a bullet
        // keeps its URL the way a paragraph's does.
        item.SetRuns(BuildRuns(paragraph, mainPart));

        // The style the paragraph referenced. A list Word writes through a style states
        // its numbering, its spacing and its indent in that style, so the reference has
        // to travel with the item or all three go unapplied on the way back out.
        item.StyleName = paragraph.ParagraphProperties?.ParagraphStyleId?.Val;

        // The indent Word gives a list item comes from the numbering level, not from the
        // paragraph: the marker hangs at left-hanging and the wrapped text sits at left.
        // Without it the engine's convention (18 pt) wraps every line wider than the
        // document's own list and the page breaks move.
        var numId = inheritance.NumberingIdFor(paragraph);
        var ilvl = paragraph.ParagraphProperties?.NumberingProperties?.NumberingLevelReference?.Val?.Value ?? 0;
        item.IndentLevel = ilvl;
        // The source numId travels with the item so a pure round trip can write the
        // preserved numbering.xml back verbatim and point the body at it. Null when
        // the paragraph had no numbering, and for a user-added item.
        item.NumId = numId;
        if (numId is int id && numbering.Indents.TryGetValue((id, ilvl), out var indent))
        {
            item.LeftIndent = indent.Left;
            item.HangingIndent = indent.Hanging;
        }

        // The marker the level states travels with the item — the glyph the renderer
        // draws ahead of the text, and the family it stands in. A numbered level's
        // placeholder ("%1.") is never read; the renderer counts those itself.
        if (numId is int markerId && !isNumbered &&
            numbering.Markers.TryGetValue((markerId, ilvl), out var marker))
        {
            item.MarkerGlyph = marker.Glyph;
            item.MarkerFontName = marker.Font;
        }

        target.AddElement(item);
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

    private static void ExtractParagraph(WordDocument target, Paragraph paragraph, MainDocumentPart mainPart, NoteTexts notes, IReadOnlyDictionary<int, CommentData> comments, StyleInheritance inheritance)
    {
        var sectPr = paragraph.ParagraphProperties?.GetFirstChild<SectionProperties>();

        // A paragraph whose only content is a w:sectPr is a section break, not a
        // paragraph: the writer puts the section's setup on an empty paragraph, and
        // reading that paragraph back as both a WordParagraph and a WordSection
        // doubles the element count and costs a page.
        if (sectPr is not null && !paragraph.Elements<Run>().Any())
        {
            target.AddElement(ReadSection(mainPart, sectPr));
            return;
        }

        // A page-break run (w:br w:type="page") ends the page where it stands: the
        // paragraph splits at it, and every segment after the first starts on a new
        // page — the shape the composer already honours through PageBreakBefore.
        foreach (var segment in SplitAtPageBreaks(paragraph))
            target.AddElement(BuildParagraph(segment, mainPart, inheritance));

        ExtractNoteReferences(target, paragraph, notes);
        ExtractCommentReferences(target, paragraph, comments);

        // A paragraph that states its own w:sectPr ends a section: the break stands
        // after the paragraph's content, carrying the geometry and the chrome that
        // sectPr states — Word's own shape, the section's setup written on its last
        // paragraph.
        if (sectPr is not null)
            target.AddElement(ReadSection(mainPart, sectPr));
    }

    /// <summary>
    /// Reads one <c>w:sectPr</c> into a section break: its page size, its margins, its
    /// header and footer distance, and its header and footer content — a reference
    /// resolved to its part, the part's text and PAGE/NUMPAGES fields read into the
    /// model's page content. A reference that resolves to nothing states no chrome.
    /// </summary>
    private static WordSection ReadSection(MainDocumentPart mainPart, SectionProperties sectPr)
    {
        var section = new WordSection();

        var pgSz = sectPr.GetFirstChild<PageSize>();
        if (pgSz is not null)
        {
            section.PageWidthPt = ReadMarginPoints(pgSz.Width?.ToString());
            section.PageHeightPt = ReadMarginPoints(pgSz.Height?.ToString());
            section.Orientation = ReadOrientation(pgSz.Orient?.Value);
        }

        var pgMar = sectPr.GetFirstChild<PageMargin>();
        if (pgMar is not null)
        {
            section.MarginTopPt = ReadMarginPoints(pgMar.Top?.ToString());
            section.MarginBottomPt = ReadMarginPoints(pgMar.Bottom?.ToString());
            section.MarginLeftPt = ReadMarginPoints(pgMar.Left?.ToString());
            section.MarginRightPt = ReadMarginPoints(pgMar.Right?.ToString());
            section.HeaderDistancePt = ReadMarginPoints(pgMar.Header?.ToString());
            section.FooterDistancePt = ReadMarginPoints(pgMar.Footer?.ToString());
        }

        // w:cols/@w:space — the default tab stop. In a single-column section this is
        // where every implicit tab lands, so a writer that substitutes its own constant
        // moves every tabbed line in the section.
        section.TabStopDistancePt =
            ReadMarginPoints(sectPr.GetFirstChild<Columns>()?.Space?.ToString());

        section.DocGridLinePitchPt =
            ReadMarginPoints(sectPr.GetFirstChild<DocGrid>()?.LinePitch?.ToString());

        section.HeaderContent = ReadPageContent(mainPart, sectPr.GetFirstChild<HeaderReference>()?.Id);
        section.FooterContent = ReadPageContent(mainPart, sectPr.GetFirstChild<FooterReference>()?.Id);

        return section;
    }

    /// <summary>
    /// Reads a header or footer part into the model's page content: every paragraph's
    /// runs as text and fields, the first stated alignment as the content's. A part the
    /// reference does not resolve to, or one that carries no items, states no chrome.
    /// </summary>
    /// <param name="mainPart">The main document part, whose relationships the id resolves in.</param>
    /// <param name="referenceId">The <c>w:headerReference</c>/<c>w:footerReference</c> id, or null.</param>
    /// <returns>The page content, or null when none is stated.</returns>
    private static WordPageContent? ReadPageContent(MainDocumentPart mainPart, string? referenceId)
    {
        if (string.IsNullOrEmpty(referenceId))
            return null;

        OpenXmlPart? part;
        try
        {
            part = mainPart.GetPartById(referenceId);
        }
        catch (ArgumentException)
        {
            // A reference to a part the package does not carry states no chrome.
            return null;
        }

        var root = part switch
        {
            HeaderPart header => (OpenXmlElement?)header.Header,
            FooterPart footer => footer.Footer,
            _ => null,
        };
        if (root is null)
            return null;

        var items = new List<WordPageContentItem>();
        var alignment = PageContentAlignment.Left;

        foreach (var paragraph in root.Elements<Paragraph>())
        {
            var justification = paragraph.ParagraphProperties?
                .GetFirstChild<Justification>()?.Val?.Value;

            // The first stated alignment is the content's — Word's own headers state one
            // alignment for the whole header in practice.
            if (alignment == PageContentAlignment.Left && justification == JustificationValues.Center)
                alignment = PageContentAlignment.Center;
            else if (alignment == PageContentAlignment.Left && justification == JustificationValues.Right)
                alignment = PageContentAlignment.Right;

            ReadParagraphItems(paragraph, items);
        }

        return items.Count == 0 ? null : new WordPageContent(alignment, items);
    }

    /// <summary>
    /// Reads a paragraph's runs into page-content items: literal text outside a field,
    /// and the PAGE and NUMPAGES instructions inside one — the text between a complex
    /// field's begin and end. The field's state runs across the paragraph's runs, the
    /// way Word writes them: begin, instruction, separate, cached value and end each
    /// stand in a run of their own. An instruction the model has no kind for states no
    /// item, and the cached value inside a field is not text.
    /// </summary>
    private static void ReadParagraphItems(Paragraph paragraph, List<WordPageContentItem> items)
    {
        string? instruction = null;
        bool inField = false;

        foreach (var run in paragraph.Elements<Run>())
        {
            foreach (var element in run)
            {
                switch (element)
                {
                    case FieldChar fieldChar when fieldChar.FieldCharType?.Value == FieldCharValues.Begin:
                        inField = true;
                        instruction = null;
                        break;
                    case FieldChar fieldChar when inField && fieldChar.FieldCharType?.Value == FieldCharValues.End:
                        AddFieldItem(instruction, items);
                        inField = false;
                        break;
                    case FieldCode fieldCode when inField:
                        instruction += fieldCode.Text;
                        break;
                    case Text text when !inField:
                        items.Add(new WordTextItem(text.Text));
                        break;
                }
            }
        }
    }

    /// <summary>Maps a field instruction onto a page-content item; an unknown one adds nothing.</summary>
    private static void AddFieldItem(string? instruction, List<WordPageContentItem> items)
    {
        var kind = instruction?.Trim().ToUpperInvariant() switch
        {
            "PAGE" => WordFieldKind.Page,
            "NUMPAGES" => WordFieldKind.NumPages,
            _ => (WordFieldKind?)null,
        };

        if (kind is { } fieldKind)
            items.Add(new WordFieldItem(fieldKind));
    }

    /// <summary>
    /// Splits a paragraph at its page-break runs (<c>w:br w:type="page"</c>): Word ends
    /// the page at the break, and everything after it — including the rest of the same
    /// paragraph — starts on the next one. Each segment keeps the paragraph's <c>w:pPr</c>
    /// and its runs (and links) in order; the break runs themselves are consumed — the
    /// segment boundary is the break — and every segment after the first carries a fresh
    /// <c>w:pageBreakBefore</c>, so the model says "new page" without carrying a break
    /// element of its own. A paragraph without a page break is returned as it stands.
    /// </summary>
    /// <remarks>
    /// A contentless segment is dropped unless it is the last: nothing renders before
    /// the break, but the paragraph mark itself lands on the new page, and Word shows
    /// it as an empty line there. Elements the model does not read from a paragraph
    /// (proofing marks, bookmarks) stay with the original — the note and comment
    /// extraction runs over it, not the segments.
    /// </remarks>
    private static List<Paragraph> SplitAtPageBreaks(Paragraph paragraph)
    {
        if (!paragraph.Descendants<Break>().Any(IsPageBreak))
            return [paragraph];

        var segments = new List<Paragraph>();
        var current = NewSegment(paragraph);

        foreach (OpenXmlElement child in paragraph.ChildElements)
        {
            switch (child)
            {
                case Run run:
                {
                    OpenXmlElement? runClone = null;
                    foreach (OpenXmlElement runChild in run.ChildElements)
                    {
                        if (runChild is Break runBreak && IsPageBreak(runBreak))
                        {
                            if (runClone is not null)
                            {
                                current.AppendChild(runClone);
                                runClone = null;
                            }

                            segments.Add(current);
                            current = NewSegment(paragraph);
                            continue;
                        }

                        runClone ??= NewRun(run);
                        runClone.AppendChild(runChild.CloneNode(true));
                    }

                    if (runClone is not null)
                        current.AppendChild(runClone);
                    break;
                }

                case Hyperlink hyperlink:
                    // A link moves as a whole: a break inside one is the link's own
                    // content, not a paragraph boundary.
                    current.AppendChild(hyperlink.CloneNode(true));
                    break;
            }
        }

        segments.Add(current);

        // Mark first, then drop: every segment after the first starts on a new page,
        // and the marking has to read the indices while the pre-break segment is
        // still in place — dropping it first would leave the first post-break
        // segment at index 0, where the marking loop never looks.
        for (var i = 1; i < segments.Count; i++)
        {
            var pPr = segments[i].ParagraphProperties;
            if (pPr is null)
            {
                pPr = new ParagraphProperties();
                segments[i].InsertAt(pPr, 0);
            }

            // The segments never reach the package as written — the model reads them
            // and the serializer rebuilds the XML — so the append position need not
            // honour CT_PPr's order.
            pPr.AppendChild(new PageBreakBefore());
        }

        // Drop the contentless segments before the first break — Word renders nothing
        // there — and keep the last one whatever it holds: the paragraph mark itself
        // lands on the new page.
        while (segments.Count > 1 && !HasInk(segments[0]))
            segments.RemoveAt(0);

        return segments;
    }

    /// <summary>
    /// Reads the paragraph mark's own run properties off <c>w:pPr/w:rPr</c>. Shared by
    /// the paragraph and the list-item paths so both carry the same statement — a mark
    /// that is not read hands its line to the document's default face, and a line sized
    /// that way is a different height.
    /// </summary>
    /// <remarks>
    /// The block is a full run-property block, so it is read into the shape the writer
    /// already consumes rather than into a list of the four properties it used to keep.
    /// Reading the face and the size and dropping the weight, the colour and the
    /// underline lost a statement on every paragraph of a document Word had formatted
    /// that way — a run-property list that grows by one property each time somebody
    /// notices one more.
    /// </remarks>
    /// <returns>
    /// The mark's formatting, every value <see langword="null"/> or <see langword="false"/>
    /// when the mark states nothing of it.
    /// </returns>
    private static RunFormatting ReadParagraphMark(ParagraphProperties? pPr)
    {
        if (pPr?.ParagraphMarkRunProperties is not { } markRPr)
            return new RunFormatting();

        string? fontName = null;
        double? fontSize = null;
        double? fontSizeCs = null;
        string? language = null;
        var bold = ReadOnOff(markRPr.GetFirstChild<Bold>());
        var italic = ReadOnOff(markRPr.GetFirstChild<Italic>());
        var boldCs = ReadOnOff(markRPr.GetFirstChild<BoldComplexScript>());
        var italicCs = ReadOnOff(markRPr.GetFirstChild<ItalicComplexScript>());
        WordColor? color = null;
        WordUnderline? underlineStyle = null;
        var underlined = false;

        if (markRPr.GetFirstChild<RunFonts>() is RunFonts markFonts)
            fontName = markFonts.Ascii?.ToString() ?? markFonts.AsciiTheme?.ToString();
        if (markRPr.GetFirstChild<FontSize>() is FontSize markSize &&
            int.TryParse(markSize.Val?.ToString(), out var markHalfPoints))
            fontSize = markHalfPoints / 2.0;
        if (markRPr.GetFirstChild<FontSizeComplexScript>() is FontSizeComplexScript markSzCs &&
            int.TryParse(markSzCs.Val?.ToString(), out var markSzCsHalfPoints))
            fontSizeCs = markSzCsHalfPoints / 2.0;
        if (markRPr.GetFirstChild<Languages>() is Languages markLang &&
            !string.IsNullOrEmpty(markLang.Val?.ToString()))
            language = markLang.Val!.ToString();

        var ink = markRPr.GetFirstChild<Color>()?.Val?.ToString();
        if (IsHexColor(ink))
            color = WordColor.FromHex(ink!);

        if (markRPr.GetFirstChild<Underline>() is Underline markUnderline)
            (underlined, underlineStyle) = ReadUnderline(markUnderline);

        return new RunFormatting
        {
            FontName = fontName,
            FontSize = fontSize,
            FontSizeCs = fontSizeCs,
            Language = language,
            Bold = bold is true,
            Italic = italic is true,
            BoldCs = boldCs is true,
            ItalicCs = italicCs is true,
            Color = color,
            Underline = underlined,
            UnderlineStyle = underlineStyle,
        };
    }

    /// <summary>
    /// Reads one <c>w:u</c>: a missing or <c>single</c> value is a plain line, <c>none</c>
    /// is an explicit clear, and any other value names a style. The same reading the run
    /// path makes, spelled once here.
    /// </summary>
    private static (bool Underlined, WordUnderline? Style) ReadUnderline(Underline underline) =>
        underline.Val?.ToString() switch
        {
            null or "single" => (true, null),
            "none" => (false, WordUnderline.None),
            var value => (true, ParseUnderline(value!)),
        };

    /// <summary>Whether the break is a page break (<c>w:br w:type="page"</c>).</summary>
    private static bool IsPageBreak(Break breakElement) =>
        string.Equals(breakElement.Type?.ToString(), "page", StringComparison.OrdinalIgnoreCase);

    /// <summary>A fresh segment carrying the paragraph's properties, ready for its runs.</summary>
    private static Paragraph NewSegment(Paragraph paragraph)
    {
        var segment = new Paragraph();
        if (paragraph.ParagraphProperties is { } pPr)
            segment.AppendChild((ParagraphProperties)pPr.CloneNode(true));
        return segment;
    }

    /// <summary>A fresh run carrying the original run's properties, ready for its content.</summary>
    private static Run NewRun(Run run)
    {
        var clone = new Run();
        if (run.RunProperties is { } rPr)
            clone.AppendChild((RunProperties)rPr.CloneNode(true));
        return clone;
    }

    /// <summary>Whether the segment carries ink — text or a tab — rather than only properties.</summary>
    private static bool HasInk(Paragraph segment) =>
        segment.Descendants<Text>().Any(t => !string.IsNullOrEmpty(t.Text)) ||
        segment.Descendants<TabChar>().Any();

    /// <summary>
    /// Builds the model paragraph one <c>w:p</c> carries: the paragraph properties from
    /// its <c>w:pPr</c> and one <see cref="WordRun"/> per <c>w:r</c>, each carrying its
    /// own <c>w:rPr</c> — the run is where the formatting lives, so a paragraph whose
    /// runs disagree (a bold label followed by plain text) stays disagreeing instead of
    /// being flattened to whichever run stated last.
    /// </summary>
    private static WordParagraph BuildParagraph(Paragraph paragraph, MainDocumentPart? mainPart, StyleInheritance inheritance)
    {
        var pPr = paragraph.ParagraphProperties;

        // The layers under the paragraph's own w:pPr seed the spacing: docDefaults, then
        // the style chain. The direct w:pPr block below overrides where it speaks.
        var inherited = inheritance.StatedFor(paragraph);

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
        double? spacingBefore = inherited.SpacingBefore;
        double? spacingAfter = inherited.SpacingAfter;
        double? lineSpacing = inherited.LineSpacing;
        WordLineSpacingRule? lineSpacingRule = inherited.LineSpacingRule;
        double? leftIndent = null;
        double? rightIndent = null;
        double? firstLineIndent = null;
        double? hangingIndent = null;
        var tabStops = new List<WordTabStop>();
        var keepWithNext = false;
        var keepLines = false;
        var pageBreakBefore = false;
        var widowControl = false;
        var borders = new Dictionary<WordBorderSide, SideBorder>();

        // The paragraph mark's own run properties (w:pPr/w:rPr): the face an empty
        // line or a break's mark line stands at. Read so a blank line stands at the
        // height Word gives it, not at the resolver's default face.
        var mark = ReadParagraphMark(pPr);

        // Every run the paragraph carries in document order — the runs inside its
        // links included — because a link's run states its own formatting like any
        // other, and hoisting one run's statement to the paragraph must weigh it too.
        foreach (var (run, _) in OrderedRuns(paragraph, mainPart))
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
            // tab in the text, so a re-save reproduces the same paragraph. A w:br
            // is the paragraph's line break — '\n' — and a re-save writes it back
            // as a w:br. A page break never reaches here in the body path (the
            // paragraph was split at it), but one inside a table cell keeps its
            // text as a line break: the closest the model can say to "the page
            // ends here" when the cell's rows must stay whole.
            foreach (OpenXmlElement child in run.Elements())
            {
                if (child is Text textElement)
                    textBuilder.Append(ReadWordText(textElement));
                else if (child is TabChar)
                    textBuilder.Append('\t');
                else if (child is Break)
                    textBuilder.Append('\n');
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

            // The lines the paragraph draws around itself. A document separates its
            // sections with a bottom border on an otherwise empty paragraph rather than
            // with a rule element, so the side has to be read or the divider is gone on
            // the re-save.
            if (pPr.ParagraphBorders is { } paragraphBorders)
                ReadParagraphBorders(paragraphBorders, borders);
        }

        var wordParagraph = new WordParagraph(text);

        // The runs carry the per-span formatting, and the runs are read first: across
        // several runs each run's own rPr is the truth, and hoisting one run's
        // statement to the paragraph would bleed it over the runs that said otherwise.
        // A single-run paragraph has no such conflict, so its run's statement also
        // answers at the paragraph — the flat reading consumers of the model expect.
        var runs = BuildRuns(paragraph, mainPart);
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

        wordParagraph.MarkFontName = mark.FontName;
        wordParagraph.MarkFontSizePt = mark.FontSize;
        wordParagraph.MarkFontSizeCs = mark.FontSizeCs;
        wordParagraph.MarkLanguage = mark.Language;
        wordParagraph.MarkBold = mark.Bold ? true : null;
        wordParagraph.MarkItalic = mark.Italic ? true : null;
        wordParagraph.MarkColor = mark.Color;
        wordParagraph.MarkUnderline = mark.UnderlineStyle
            ?? (mark.Underline ? WordUnderline.Single : null);
        wordParagraph.MarkBoldComplexScript = mark.BoldCs ? true : null;
        wordParagraph.MarkItalicComplexScript = mark.ItalicCs ? true : null;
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
        foreach (var (side, border) in borders)
            wordParagraph.BorderSides[side] = border;

        if (runs.Count > 0)
            wordParagraph.SetRuns(runs);

        return wordParagraph;
    }

    /// <summary>
    /// One <see cref="WordRun"/> per <c>w:r</c> that carries text, each with the
    /// formatting its own <c>w:rPr</c> states — and, for a run inside a
    /// <c>w:hyperlink</c>, the link's URL as <see cref="WordRun.HyperlinkUrl"/>.
    /// A run with no text carries no ink, so it is dropped rather than laid out as
    /// an empty span.
    /// </summary>
    private static List<WordRun> BuildRuns(Paragraph paragraph, MainDocumentPart? mainPart)
    {
        var runs = new List<WordRun>();

        foreach (var (run, url) in OrderedRuns(paragraph, mainPart))
        {
            var text = new System.Text.StringBuilder();
            foreach (OpenXmlElement child in run.Elements())
            {
                if (child is Text textElement)
                    text.Append(ReadWordText(textElement));
                else if (child is TabChar)
                    text.Append('\t');
                else if (child is Break)
                    text.Append('\n');
            }

            if (text.Length == 0)
                continue;

            var wordRun = BuildRun(run, text.ToString());
            if (url is not null)
                wordRun.HyperlinkUrl = url;

            runs.Add(wordRun);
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

        // The complex-script size and the proofing language travel with the run:
        // a document that states them keeps them across the round trip.
        if (rPr.FontSizeComplexScript?.Val != null &&
            int.TryParse(rPr.FontSizeComplexScript.Val.ToString(), out var szCsHalfPoints))
            wordRun.FontSizeCs = szCsHalfPoints / 2.0;

        if (rPr.Languages?.Val is { } language && !string.IsNullOrEmpty(language.ToString()))
            wordRun.Language = language.ToString();

        if (rPr.RunFonts is RunFonts runFonts && runFonts.Ascii != null)
            wordRun.FontName = runFonts.Ascii.ToString();

        // A run colour: "auto" and an unparseable triplet mean "the document's text
        // colour", which the renderer already answers with black — stated as null.
        var runColor = rPr.Color?.Val?.ToString();
        if (IsHexColor(runColor))
            wordRun.Color = WordColor.FromHex(runColor!);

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
        wordRun.BoldComplexScript = ReadOnOff(rPr.BoldComplexScript);
        wordRun.ItalicComplexScript = ReadOnOff(rPr.ItalicComplexScript);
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
        => IsHexColor(value) ? WordColor.FromHex(value!.TrimStart('#')) : WordColor.Black;

    /// <summary>
    /// Reads <c>w:sz</c> off a border element: eighths of a point, the unit OOXML states
    /// border weights in. Returns null when the source states none or states zero, so the
    /// renderer falls back to the style's default weight.
    /// </summary>
    private static double? ReadBorderWidth(DocumentFormat.OpenXml.UInt32Value? size)
        => size?.Value is uint eighths && eighths > 0 ? eighths / 8.0 : null;

    /// <summary>
    /// True when the value is a six-digit hexadecimal colour. OOXML spells "no colour"
    /// as <c>auto</c> on both <c>w:color</c> and <c>w:fill</c>, and an <c>auto</c> or a
    /// truncated value must not be read as one.
    /// </summary>
    /// <param name="value">The attribute value as written, or null.</param>
    /// <returns>True when the value names a parseable RGB triplet.</returns>
    private static bool IsHexColor(string? value)
    {
        var hex = value?.TrimStart('#');
        return hex is { Length: 6 } &&
               long.TryParse(hex, System.Globalization.NumberStyles.HexNumber,
                   System.Globalization.CultureInfo.InvariantCulture, out _);
    }

    /// <summary>
    /// Extracts a table from OOXML, producing WordTable with rows, cells, and metadata.
    /// </summary>
    private static void ExtractTable(WordDocument target, Table table, MainDocumentPart mainPart, StyleInheritance inheritance)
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
                        style.Value, ReadBorderColour(border.Color?.ToString()),
                        ReadBorderWidth(border.Size));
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

            // Table indentation — <w:tblInd>, in points. A document that pushed the table
            // off the left margin has it there for a reason; dropping the element slides
            // the whole table back onto the margin and reflows every line under it.
            if (tblProps.TableIndentation is { } tblInd
                && ReadMarginPoints(tblInd.Width?.ToString()) is double indent)
                wordTable.Indentation = indent;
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
                    // w:fill is ST_HexColorAuto: "auto" is a legal value stating no fill,
                    // and it does not parse as hex. Reading it as one throws, and the
                    // throw costs the whole table — the same trap w:color="auto" set on
                    // borders, closed in ReadBorderColour.
                    var fill = shadingEl.Fill?.ToString();
                    shading = IsHexColor(fill) ? fill : null;
                    if (!string.IsNullOrEmpty(shadingEl.Val?.ToString()))
                        borderColor = shadingEl.Val.ToString();
                }

                // The cell's paragraphs, kept as paragraphs: a cell carrying three
                // lines is three lines, not one run of concatenated text — the
                // structure and the per-run formatting both survive the load.
                var paragraphs = cell.Elements<Paragraph>()
                    .Select(cellPara => BuildParagraph(cellPara, mainPart, inheritance))
                    .ToList();

                foreach (Paragraph cellPara in cell.Elements<Paragraph>())
                    foreach (var (run, _) in OrderedRuns(cellPara, mainPart))
                        foreach (OpenXmlElement child in run.Elements())
                        {
                            if (child is Text textElement)
                                textBuilder.Append(ReadWordText(textElement));
                            else if (child is TabChar)
                                textBuilder.Append('\t');
                            else if (child is Break)
                                textBuilder.Append('\n');
                        }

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

                    // The cell's own padding, read side by side in points. A cell that
                    // states none keeps null and inherits the table's w:tblCellMar.
                    Margins = ReadCellMargins(cell),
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
                    CellMargins = c.Margins,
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
    /// Reads the paragraph's own <c>w:pBdr</c>: the sides it names, each as the style and
    /// the colour it states. Read the way a cell's <c>w:tcBorders</c> is — a side stated
    /// <c>nil</c> or <c>none</c> is an explicit clear, and a side the paragraph does not
    /// name is left out rather than invented.
    /// </summary>
    /// <param name="borders">The paragraph's border element.</param>
    /// <param name="into">The map the stated sides are read into.</param>
    private static void ReadParagraphBorders(
        ParagraphBorders borders, IDictionary<WordBorderSide, SideBorder> into)
    {
        (WordBorderSide, BorderType?)[] sides =
        [
            (WordBorderSide.Top, borders.TopBorder),
            (WordBorderSide.Left, borders.LeftBorder),
            (WordBorderSide.Bottom, borders.BottomBorder),
            (WordBorderSide.Right, borders.RightBorder),
        ];

        foreach (var (side, border) in sides)
        {
            if (border is null)
                continue;

            var val = border.Val?.ToString();
            if (val is "nil" or "none")
            {
                into[side] = new SideBorder(WordBorder.None, null);
                continue;
            }

            var style = ParseBorderStyle(val);
            if (style is null)
                continue;

            into[side] = new SideBorder(style.Value, ReadBorderColour(border.Color?.ToString()),
                ReadBorderWidth(border.Size), ReadBorderSpace(border.Space));
        }
    }

    /// <summary>
    /// Reads <c>w:space</c> — the gap in points between the text and the line's near edge.
    /// A stated zero is kept as stated; a side that states none reads as
    /// <see langword="null"/> and the renderer draws it tight, the answer the engine gave
    /// before the attribute was read.
    /// </summary>
    private static double? ReadBorderSpace(DocumentFormat.OpenXml.UInt32Value? space)
        => space?.Value is uint points ? points : null;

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

            borders[side] = new SideBorder(style.Value, ReadBorderColour(border.Color?.ToString()),
                ReadBorderWidth(border.Size));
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

        /// <summary>
        /// The cell's own <c>w:tcMar</c>, in points, or <see langword="null"/> when the
        /// cell states none and inherits the table's. A cell that narrows its own padding
        /// to pack more text per line sits differently once the padding is dropped.
        /// </summary>
        public WordCellMargins? Margins { get; set; }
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
    /// Reads <c>w:pgSz/@w:orient</c> into the model's orientation, or <see langword="null"/>
    /// when the page states none. Word states an orientation twice — the attribute and the
    /// width and height it agrees with — and a document whose two disagree is read by the
    /// attribute: the statement, not the implication.
    /// </summary>
    private static WordPageOrientation? ReadOrientation(PageOrientationValues? orient)
        => orient == PageOrientationValues.Landscape
            ? WordPageOrientation.Landscape
            : orient == PageOrientationValues.Portrait
                ? WordPageOrientation.Portrait
                : null;

    /// <summary>
    /// Reads a cell's own <c>w:tcMar</c> into points, or <see langword="null"/> when the
    /// cell states no padding of its own. Scoped to the cell, so a nested table's margins
    /// cannot leak into the cell that holds it.
    /// </summary>
    private static WordCellMargins? ReadCellMargins(TableCell cell)
    {
        // Scoped to this cell's own w:tcPr — a nested table inside the cell carries its
        // own cells, and their padding is not this cell's.
        var tcMar = cell.Elements<TableCellProperties>()
            .Select(properties => properties.GetFirstChild<TableCellMargin>())
            .FirstOrDefault(margin => margin is not null);
        if (tcMar is null)
            return null;

        var margins = new WordCellMargins
        {
            Top = ReadMarginPoints(tcMar.TopMargin?.Width?.ToString()),
            Bottom = ReadMarginPoints(tcMar.BottomMargin?.Width?.ToString()),
            Left = ReadMarginPoints(tcMar.LeftMargin?.Width?.ToString()),
            Right = ReadMarginPoints(tcMar.RightMargin?.Width?.ToString()),
        };

        return margins.Top.HasValue || margins.Bottom.HasValue
            || margins.Left.HasValue || margins.Right.HasValue
            ? margins
            : null;
    }

    // XML whitespace is #x20, #x9, #xA and #xD and nothing else. A non-breaking space is
    // a character, not whitespace, however char.IsWhiteSpace calls it — and trimming it
    // glues together the words it separated: "gRPC retenu" arrived as "gRPCretenu".
    private static readonly char[] XmlWhitespace = [' ', '\t', '\r', '\n'];

    /// <summary>
    /// Reads one <c>w:t</c>'s text the way Word renders it: a <c>w:t</c> that does not
    /// carry <c>xml:space="preserve"</c> has its leading and trailing whitespace
    /// stripped, and one that does keeps every character.
    /// </summary>
    /// <remarks>
    /// Reading the raw characters instead hands the model spaces Word would have
    /// removed. Writing them back — the serializer marks every <c>w:t</c>
    /// <c>xml:space="preserve"</c> — puts them on the page: a space the source document
    /// never showed, on a line that then wraps somewhere else, and every line below it
    /// moves with it. The strip stops at XML's own four characters: a non-breaking space
    /// is outside them and is a character the author put there.
    /// </remarks>
    private static string ReadWordText(Text textElement)
    {
        var raw = textElement.Text ?? string.Empty;
        return textElement.Space?.Value == SpaceProcessingModeValues.Preserve
            ? raw
            : raw.Trim(XmlWhitespace);
    }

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
            model.PageOrientation = ReadOrientation(pgSz.Orient?.Value) ?? model.PageOrientation;
        }

        var pgMar = sectPr.GetFirstChild<PageMargin>();
        if (pgMar is not null)
        {
            model.MarginTopPt = ReadMarginPoints(pgMar.Top?.ToString());
            model.MarginBottomPt = ReadMarginPoints(pgMar.Bottom?.ToString());
            model.MarginLeftPt = ReadMarginPoints(pgMar.Left?.ToString());
            model.MarginRightPt = ReadMarginPoints(pgMar.Right?.ToString());
            model.HeaderDistancePt = ReadMarginPoints(pgMar.Header?.ToString());
            model.FooterDistancePt = ReadMarginPoints(pgMar.Footer?.ToString());
        }

        // The document-global default tab stop, read the same way — the final sectPr's.
        model.TabStopDistancePt =
            ReadMarginPoints(sectPr.GetFirstChild<Columns>()?.Space?.ToString());

        model.DocGridLinePitchPt =
            ReadMarginPoints(sectPr.GetFirstChild<DocGrid>()?.LinePitch?.ToString());
    }

    #endregion
}
