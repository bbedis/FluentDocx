using System.Globalization;
using System.Text;
using AngleSharp.Dom;
using AngleSharp.Html.Parser;
using FluentDocx.Model;

namespace FluentDocx.Operations;

using RunState = ImportMapping.RunState;
using InlineBuffer = ImportMapping.InlineBuffer;

/// <summary>
/// HTML → the in-memory model (FR-25). AngleSharp is a spec-compliant HTML5 parser, so
/// malformed markup recovers instead of throwing and an import is best-effort by
/// construction — the same contract <see cref="Serialization.OpenXmlDocxLoader"/> keeps.
/// </summary>
/// <remarks>
/// <para>
/// The walk is block-flow: block-level children become elements, everything else
/// contributes the text it carries to the paragraph being accumulated. A tag the model
/// has no equivalent for is walked through rather than raised, so an imported document
/// keeps its words even where it cannot keep its markup.
/// </para>
/// <para>
/// The target is <see cref="HtmlConverter"/>'s own output as much as a browser's: the two
/// directions are one mapping read in both senses, so a document this library exported
/// comes back as the document it was. That is why an explicit <c>&lt;p&gt;</c> states a
/// paragraph even when it is empty — <c>&lt;p&gt;&lt;/p&gt;</c> is how a blank line is
/// written — and why runs are never merged: one run per span out, one span per run back.
/// </para>
/// </remarks>
internal static class HtmlImporter
{
    /// <summary>
    /// The face a monospace tag names. The package ships Inter and nothing monospaced
    /// (FR-22), so a document importing code states a family that substitutes.
    /// </summary>
    private const string MonospaceFamily = "Courier New";

    /// <summary>
    /// The tags that end a paragraph. Everything else is inline — its text joins the
    /// paragraph being accumulated rather than starting one of its own.
    /// </summary>
    private static readonly HashSet<string> BlockTags = new(StringComparer.Ordinal)
    {
        "ADDRESS", "ARTICLE", "ASIDE", "BLOCKQUOTE", "BODY", "CENTER", "DIV", "FOOTER",
        "H1", "H2", "H3", "H4", "H5", "H6", "H7", "H8", "H9", "HR", "HEADER", "MAIN",
        "OL", "P", "PRE", "SECTION", "TABLE", "UL",
        // A picture is a document element, not run text — this is where HtmlConverter
        // writes one, with no paragraph around it.
        "IMG",
    };

    /// <summary>
    /// The tags with no model equivalent. Each is recorded once, under its kind, rather
    /// than raised: an import states what it dropped instead of failing on it.
    /// </summary>
    private static readonly string[] DroppedKinds =
    [
        "script", "style", "link", "nav", "form", "input", "button", "select", "textarea",
        "svg", "math", "iframe", "canvas", "video", "audio", "object", "embed",
    ];

    /// <summary>Imports an HTML string into <paramref name="target"/>.</summary>
    /// <param name="target">The document to fill.</param>
    /// <param name="html">The markup.</param>
    /// <param name="baseFolder">
    /// The folder a relative <c>src</c> resolves against, or <see langword="null"/> when the
    /// markup came from a stream or from text and names no folder.
    /// </param>
    public static void Import(WordDocument target, string html, string? baseFolder = null)
    {
        ArgumentNullException.ThrowIfNull(target);
        ArgumentNullException.ThrowIfNull(html);

        Import(target, new HtmlParser().ParseDocument(html), baseFolder);
    }

    /// <summary>
    /// Imports HTML from <paramref name="source"/>. The stream is read to text with a BOM
    /// honoured and UTF-8 the fallback; the caller's stream is left open.
    /// </summary>
    /// <param name="target">The document to fill.</param>
    /// <param name="source">The stream carrying the HTML.</param>
    /// <remarks>
    /// A stream names no folder, so a relative <c>src</c> is refused rather than resolved
    /// against the process's working directory.
    /// </remarks>
    public static void Import(WordDocument target, Stream source)
    {
        ArgumentNullException.ThrowIfNull(target);
        ArgumentNullException.ThrowIfNull(source);

        using var reader = new StreamReader(source, Encoding.UTF8, detectEncodingFromByteOrderMarks: true, leaveOpen: true);
        Import(target, new HtmlParser().ParseDocument(reader.ReadToEnd()), baseFolder: null);
    }

    private static void Import(WordDocument target, IDocument document, string? baseFolder)
    {
        AppendFlow(target, document.Body, baseFolder);
        ImportProperties(target, document);
        RecordDropped(target, document);
    }

    /// <summary>
    /// Walks <paramref name="node"/> in document order: a block child becomes an element
    /// and ends the paragraph being accumulated, an inline child contributes text to it.
    /// </summary>
    private static void AppendFlow(WordDocument target, INode? node, string? baseFolder)
    {
        if (node is null)
        {
            return;
        }

        var runs = new InlineBuffer();
        foreach (var child in ChildNodes(node))
        {
            if (child is not IElement element)
            {
                // A text node is content; a comment states nothing the model can carry.
                if (child.NodeType == NodeType.Text)
                {
                    runs.Add(child.TextContent ?? string.Empty, default);
                }

                continue;
            }

            if (IsBlock(element.TagName))
            {
                EmitFlow(target, runs);
                runs = new InlineBuffer();
                AppendElement(target, element, baseFolder);
            }
            else if (IsDropped(element.TagName))
            {
                // Script, navigation, a form's controls: nothing here is a document.
            }
            else if (element.TagName.Equals("A", StringComparison.Ordinal)
                && ImportMapping.IsSafeScheme(element.GetAttribute("href")))
            {
                // A link standing in the flow rather than inside a block is a document
                // element — this is how HtmlConverter writes a WordHyperlink, with no
                // paragraph around it.
                EmitFlow(target, runs);
                runs = new InlineBuffer();
                target.AddHyperlink(element.TextContent ?? string.Empty, element.GetAttribute("href")!);
            }
            else
            {
                AppendInline(runs, element, default);
            }
        }

        EmitFlow(target, runs);
    }

    /// <summary>Emits one block element: a heading, a rule, a list, a table, an image, or nested flow.</summary>
    private static void AppendElement(WordDocument target, IElement element, string? baseFolder)
    {
        var tag = element.TagName.ToUpperInvariant();

        if (tag.Length == 2 && tag[0] == 'H' && char.IsDigit(tag[1]))
        {
            Emit(target, element, CollectInline(element, InlineStateOf(element)), level: tag[1] - '0');
            return;
        }

        switch (tag)
        {
            case "HR":
                target.AddRule();
                break;

            case "P":
                Emit(target, element, CollectInline(element, InlineStateOf(element)));
                break;

            case "PRE":
                // Whitespace is the content: the runs keep it exactly as written.
                Emit(target, element,
                    CollectInline(element, InlineStateOf(element) with { FontName = MonospaceFamily }));
                break;

            case "UL":
            case "OL":
                AppendList(target, element, numbered: tag == "OL", depth: 0);
                break;

            case "TABLE":
                target.AddElement(BuildTable(element));
                break;

            case "IMG":
                AppendImage(target, element, baseFolder);
                break;

            default:
                // A section break is how this library's own HTML states one
                // (HtmlConverter writes a div carrying this declaration).
                if (ImportMapping.StatesPageBreakBefore(element.GetAttribute("style")))
                {
                    target.AddSection();
                }

                AppendFlow(target, element, baseFolder);
                break;
        }
    }

    /// <summary>
    /// Adds the items of one list. A nested list is walked from inside the item it sits
    /// in, one level deeper — the page's own nesting is the model's <c>IndentLevel</c>.
    /// </summary>
    private static void AppendList(WordDocument target, IElement list, bool numbered, int depth)
    {
        foreach (var child in ChildNodes(list))
        {
            if (child is not IElement element || !element.TagName.Equals("LI", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            // Text and runs both, the way the DOCX loader builds one: Text is what the
            // outbound converters state, the runs are what carries its formatting.
            var runs = CollectInline(element);
            var item = new WordListItem(string.Concat(runs.Select(run => run.Text)), numbered)
            {
                IndentLevel = depth,
            };
            item.SetRuns(runs);
            target.AddElement(item);

            foreach (var nested in ChildNodes(element))
            {
                if (nested is IElement nestedList && nestedList.TagName is "UL" or "OL")
                {
                    AppendList(target, nestedList, nestedList.TagName == "OL", depth + 1);
                }
            }
        }
    }

    /// <summary>
    /// Builds one table. A <c>thead</c> anywhere in it states a repeating header row, which
    /// is the only thing the wrapper carries the model can read. The same builder answers a
    /// table standing in the body and one standing in a cell.
    /// </summary>
    private static WordTable BuildTable(IElement table)
    {
        var word = new WordTable();
        var repeatHeader = false;

        foreach (var child in ChildNodes(table))
        {
            if (child is not IElement element)
            {
                continue;
            }

            var tag = element.TagName.ToUpperInvariant();
            if (tag == "TR")
            {
                word.AddRow(BuildRow(element));
                continue;
            }

            if (tag is "THEAD" or "TBODY" or "TFOOT")
            {
                repeatHeader |= tag == "THEAD";
                foreach (var row in ChildNodes(element))
                {
                    if (row is IElement rowElement && rowElement.TagName.Equals("TR", StringComparison.OrdinalIgnoreCase))
                    {
                        word.AddRow(BuildRow(rowElement));
                    }
                }
            }
        }

        if (repeatHeader)
        {
            word.RepeatHeader();
        }

        return word;
    }

    private static WordRow BuildRow(IElement row)
    {
        var word = new WordRow();
        foreach (var child in ChildNodes(row))
        {
            if (child is not IElement element)
            {
                continue;
            }

            var tag = element.TagName.ToUpperInvariant();
            if (tag is not ("TD" or "TH"))
            {
                continue;
            }

            var isHeader = tag == "TH";
            var colspan = ReadCount(element.GetAttribute("colspan"));
            var rowspan = ReadCount(element.GetAttribute("rowspan"));
            WordColor? shade = ImportMapping.TryColor(
                ImportMapping.CssValue(element.GetAttribute("style"), "background-color"), out var parsed)
                ? parsed
                : null;

            // A cell states its text, not its runs: the model's cell carries one string,
            // and that is what HtmlConverter writes back out.
            var runs = new InlineBuffer();
            AppendInline(runs, element, default);
            var text = string.Concat(runs.Runs.Select(run => run.Text));

            // A table inside a cell travels as the cell's own nested element — the model
            // carries one and the serializer writes one — because a cell holding nested
            // elements states those and not its text.
            var nested = ChildNodes(element).OfType<IElement>()
                .Where(child => child.TagName.Equals("TABLE", StringComparison.OrdinalIgnoreCase))
                .Select(BuildTable)
                .ToList();

            word.AddCell(cell =>
            {
                cell.Text = text;
                cell.Bold = isHeader;
                cell.ColSpan = colspan;
                cell.RowSpan = rowspan;
                cell.ShadeColor = shade;

                if (nested.Count == 0)
                {
                    return;
                }

                if (text.Length > 0)
                {
                    cell.Elements.Add(new WordParagraph(text));
                }

                foreach (var table in nested)
                {
                    cell.Elements.Add(table);
                }
            });
        }

        return word;
    }

    /// <summary>A <c>colspan</c>/<c>rowspan</c> count: anything unreadable is one.</summary>
    private static int ReadCount(string? attribute) =>
        int.TryParse(attribute, out var value) && value > 1 ? value : 1;

    /// <summary>
    /// Adds the picture an <c>img</c> names. Importing markup is accepting untrusted
    /// input, so the two routes out of it are closed off: a <c>data:</c> URI decodes to
    /// bytes, and a scheme-less relative <c>src</c> resolves against the input's own
    /// folder. An absolute path, a <c>file:</c> URL, a path normalising outside that
    /// folder and every network scheme are refused and recorded — an import performs no
    /// fetch and reads nothing the caller did not hand it.
    /// </summary>
    private static void AppendImage(WordDocument target, IElement element, string? baseFolder)
    {
        var src = element.GetAttribute("src");

        if (!ImportMapping.TryReadImageData(src, baseFolder, out var data, out var refusal))
        {
            Record(target, $"html/img: {refusal}");
            return;
        }

        string format;
        try
        {
            // The bytes decide the format, not the declared mime: a part type the image
            // is not writes a document that opens with a broken picture.
            format = WordImage.InferFormat(data);
        }
        catch (ArgumentException)
        {
            Record(target, "html/img: the bytes carry no recognised signature");
            return;
        }

        target.AddImage(data, format,
            PxToPt(element.GetAttribute("width")), PxToPt(element.GetAttribute("height")));
    }

    /// <summary>
    /// A CSS reference pixel to points. <see cref="HtmlConverter"/> writes px at 96 dpi, so
    /// an integer px width comes back as the same integer: <c>px × 72/96</c> and its own
    /// inverse are exact on the integers either side of them.
    /// </summary>
    private static double? PxToPt(string? attribute) =>
        double.TryParse(attribute, NumberStyles.Float, CultureInfo.InvariantCulture, out var px) && px > 0
            ? px * 72.0 / 96.0
            : null;

    /// <summary>
    /// Reads the document head: <c>title</c> and the three <c>meta</c> names the outbound
    /// converter writes. Anything else a head states is not a document property.
    /// </summary>
    private static void ImportProperties(WordDocument target, IDocument document)
    {
        var properties = target.Model.Properties;

        if (document.QuerySelector("title") is { } title)
        {
            SetIfStateable(title.TextContent, value => properties.Title = value);
        }

        MetaContent(document, "author", value => properties.Author = value);
        MetaContent(document, "keywords", value => properties.Keywords = value);
        MetaContent(document, "description", value => properties.Comments = value);
    }

    private static void MetaContent(IDocument document, string name, Action<string> apply)
    {
        if (document.QuerySelector($"meta[name=\"{name}\"]") is { } meta)
        {
            SetIfStateable(meta.GetAttribute("content"), apply);
        }
    }

    private static void SetIfStateable(string? value, Action<string> apply)
    {
        if (!string.IsNullOrWhiteSpace(value))
        {
            apply(value.Trim());
        }
    }

    private static void Record(WordDocument target, string issue) => target.Model.LoadIssues.Add(issue);

    /// <summary>Collects the inline content of a block element into runs.</summary>
    private static List<WordRun> CollectInline(IElement element, RunState start = default)
    {
        var runs = new InlineBuffer();
        foreach (var child in ChildNodes(element))
        {
            if (child is IElement childElement)
            {
                AppendInline(runs, childElement, start);
            }
            else if (child.NodeType == NodeType.Text)
            {
                runs.Add(child.TextContent ?? string.Empty, start);
            }
        }

        return runs.Runs;
    }

    /// <summary>
    /// Contributes one inline element to the runs being accumulated. <c>br</c> is a line
    /// break — the serializer already writes each newline in a run's text as a <c>w:br</c>,
    /// so a break costs one character and not an element of its own.
    /// </summary>
    private static void AppendInline(InlineBuffer runs, IElement element, RunState state)
    {
        var tag = element.TagName.ToUpperInvariant();

        // A block inside inline content states an element of its own, and a tag with no
        // model equivalent states nothing at all; neither belongs in this paragraph.
        if (tag is "UL" or "OL" or "TABLE" || IsDropped(tag))
        {
            return;
        }

        state = FromTag(state, tag, element);

        if (tag == "BR")
        {
            runs.Add("\n", state);
            return;
        }

        foreach (var child in ChildNodes(element))
        {
            if (child is IElement childElement)
            {
                AppendInline(runs, childElement, state);
            }
            else if (child.NodeType == NodeType.Text)
            {
                runs.Add(child.TextContent ?? string.Empty, state);
            }
        }
    }

    /// <summary>
    /// Applies one tag to the formatting state its text inherits. Nesting composes and a
    /// tag ends with its own element, because the state is a value and not a mutation.
    /// </summary>
    private static RunState FromTag(RunState state, string tag, IElement element)
    {
        state = tag switch
        {
            "B" or "STRONG" => state with { Bold = true },
            "I" or "EM" => state with { Italic = true },
            "U" or "INS" => state with { Underline = true },
            "S" or "DEL" or "STRIKE" => state with { Strike = true },
            "CODE" or "KBD" or "SAMP" or "TT" => state with { FontName = MonospaceFamily },
            "SUP" => state with { VerticalText = WordVerticalTextAlignment.Superscript },
            "SUB" => state with { VerticalText = WordVerticalTextAlignment.Subscript },
            "MARK" => state with { Highlight = HighlightOf(element) },
            "FONT" => ColorOf(element.GetAttribute("color")) is { } legacy ? state with { Color = legacy } : state,
            "A" => ImportMapping.IsSafeScheme(element.GetAttribute("href"))
                ? state with { HyperlinkUrl = element.GetAttribute("href") }
                : state,
            _ => state,
        };

        return FromStyle(state, element);
    }

    /// <summary>
    /// Reads the declarations of a <c>style</c> attribute that name a run property. A
    /// value that does not parse is ignored, never guessed; a class or an id maps to
    /// nothing at all, the model having no selector surface.
    /// </summary>
    private static RunState FromStyle(RunState state, IElement element)
    {
        var style = element.GetAttribute("style");
        if (string.IsNullOrEmpty(style))
        {
            return state;
        }

        if (ImportMapping.CssValue(style, "font-weight") is "bold" or "bolder" or "600" or "700" or "800" or "900")
        {
            state = state with { Bold = true };
        }

        if (ImportMapping.CssValue(style, "font-style") is "italic" or "oblique")
        {
            state = state with { Italic = true };
        }

        var decoration = ImportMapping.CssValue(style, "text-decoration");
        if (decoration?.Contains("underline") is true)
        {
            state = state with { Underline = true };
        }

        if (decoration?.Contains("line-through") is true)
        {
            state = state with { Strike = true };
        }

        return ColorOf(ImportMapping.CssValue(style, "color")) is { } color ? state with { Color = color } : state;
    }

    /// <summary>The highlight a <c>mark</c> states, or the plain one when it states none.</summary>
    private static WordHighlight HighlightOf(IElement element) =>
        ImportMapping.TryHighlight(element.GetAttribute("data-highlight"), out var highlight)
            ? highlight!.Value
            : WordHighlight.Yellow;

    private static WordColor? ColorOf(string? text) =>
        ImportMapping.TryColor(text, out var color) ? color : null;

    /// <summary>
    /// The formatting a block's own <c>style</c> states for the text it holds — a
    /// <c>&lt;p style="font-weight:bold"&gt;</c> bolds its words, as CSS has it.
    /// </summary>
    private static RunState InlineStateOf(IElement element) => FromStyle(default, element);

    /// <summary>
    /// Adds the accumulated runs as one paragraph at <paramref name="level"/> when the
    /// source stated a heading, carrying the alignment the block's own <c>style</c> states.
    /// </summary>
    private static void Emit(WordDocument target, IElement element, List<WordRun> runs, int? level = null)
    {
        var paragraph = Build(runs);

        if (ImportMapping.TryAlignment(
                ImportMapping.CssValue(element.GetAttribute("style"), "text-align"), out var alignment))
        {
            paragraph.Alignment = alignment;
        }

        if (level is { } headingLevel)
        {
            paragraph.HeadingLevel = headingLevel;
        }

        target.AddElement(paragraph);
    }

    /// <summary>
    /// Adds a paragraph accumulated from loose flow text. Whitespace-only content states
    /// nothing and adds nothing — an explicit <c>&lt;p&gt;</c> goes through
    /// <see cref="Emit"/> instead, empty or not.
    /// </summary>
    private static void EmitFlow(WordDocument target, InlineBuffer runs)
    {
        if (runs.Runs.TrueForAll(run => string.IsNullOrWhiteSpace(run.Text)))
        {
            return;
        }

        target.AddElement(Build(runs.Runs));
    }

    private static WordParagraph Build(List<WordRun> runs)
    {
        // The parameterless constructor: WordParagraph(string) puts a run of its own in,
        // and an import states no run the markup did not carry.
        var paragraph = new WordParagraph();
        foreach (var run in runs)
        {
            paragraph.AddRun(run);
        }

        return paragraph;
    }

    /// <summary>Child nodes in document order — text and elements interleaved.</summary>
    private static IEnumerable<INode> ChildNodes(INode parent)
    {
        for (var child = parent.FirstChild; child is not null; child = child.NextSibling)
        {
            yield return child;
        }
    }

    private static bool IsBlock(string tagName) => BlockTags.Contains(tagName.ToUpperInvariant());

    private static bool IsDropped(string tagName) =>
        Array.IndexOf(DroppedKinds, tagName.ToLowerInvariant()) >= 0;

    /// <summary>
    /// The CSS properties that place a thing on a page. A browser's job, not a document's:
    /// the model states no position and no flow, so one that states any is recorded.
    /// </summary>
    private static readonly string[] LayoutProperties = ["float", "flex", "grid", "position"];

    /// <summary>
    /// Records the kinds of element this import could not carry, once each. An import
    /// states what it dropped instead of failing on it — the loader's own idiom.
    /// </summary>
    private static void RecordDropped(WordDocument target, IDocument document)
    {
        foreach (var kind in DroppedKinds)
        {
            if (document.QuerySelectorAll(kind).Length > 0)
            {
                Record(target, $"html/{kind}: no model equivalent, dropped");
            }
        }

        if (document.GetDescendants().Any(node => node.NodeType == NodeType.Comment))
        {
            Record(target, "html/comment: no model equivalent, dropped");
        }

        if (document.QuerySelectorAll("*").Any(element =>
                LayoutProperties.Any(property =>
                    ImportMapping.CssValue(element.GetAttribute("style"), property) is not null)))
        {
            Record(target, "html/layout: CSS layout is a browser's job, not a document's");
        }
    }

}