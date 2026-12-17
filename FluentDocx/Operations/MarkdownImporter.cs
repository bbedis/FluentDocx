using System.Text;
using FluentDocx.Model;
using Markdig;
using Markdig.Extensions.Tables;
using Markdig.Syntax;
using Markdig.Syntax.Inlines;

namespace FluentDocx.Operations;

using RunState = ImportMapping.RunState;
using InlineBuffer = ImportMapping.InlineBuffer;

/// <summary>
/// Markdown → the in-memory model (FR-25), mapped to the same target as
/// <see cref="HtmlImporter"/> so both formats produce the same document from the same
/// source. One pipeline, built once: <c>UseAdvancedExtensions</c> is what buys pipe tables,
/// strikethrough, footnotes and task lists in a single call, and is the whole reason Markdig
/// is a dependency here rather than a hand-rolled scanner.
/// </summary>
/// <remarks>
/// Raw HTML is skipped rather than fed through <see cref="HtmlImporter"/> — a decision, not a
/// default, and a one-line change if a caller asks for it. The two positions are not the same
/// loss: a raw HTML <em>block</em> holds words the model has nowhere to put, so it is named in
/// <see cref="WordDocument.LoadIssues"/>; a raw HTML <em>span</em> holds only tags, and the
/// words between them arrive as ordinary text, so nothing is lost and nothing is named.
/// </remarks>
internal static class MarkdownImporter
{
    /// <summary>The face a code span names. The package ships no monospace family (FR-22).</summary>
    private const string MonospaceFamily = "Courier New";

    private static readonly MarkdownPipeline Pipeline =
        new MarkdownPipelineBuilder().UseAdvancedExtensions().Build();

    /// <summary>Imports Markdown into <paramref name="target"/>.</summary>
    /// <param name="target">The document to fill.</param>
    /// <param name="markdown">The markup.</param>
    /// <param name="baseFolder">
    /// The folder a relative image destination resolves against, or <see langword="null"/>
    /// when the markup came from a stream or from text and names no folder.
    /// </param>
    public static void Import(WordDocument target, string markdown, string? baseFolder = null)
    {
        ArgumentNullException.ThrowIfNull(target);
        ArgumentNullException.ThrowIfNull(markdown);

        Import(target, Markdown.Parse(markdown, Pipeline), baseFolder);
    }

    /// <summary>
    /// Imports Markdown from <paramref name="source"/>. The stream is read to text with a BOM
    /// honoured and UTF-8 the fallback; the caller's stream is left open.
    /// </summary>
    /// <param name="target">The document to fill.</param>
    /// <param name="source">The stream carrying the markup.</param>
    public static void Import(WordDocument target, Stream source)
    {
        ArgumentNullException.ThrowIfNull(target);
        ArgumentNullException.ThrowIfNull(source);

        using var reader = new StreamReader(source, Encoding.UTF8, detectEncodingFromByteOrderMarks: true, leaveOpen: true);
        Import(target, Markdown.Parse(reader.ReadToEnd(), Pipeline), baseFolder: null);
    }

    /// <param name="target">The document being filled.</param>
    /// <param name="BaseFolder">
    /// The folder a relative image resolves against, or <see langword="null"/> when the
    /// markup names none. Threaded with the target because every leaf of the walk can reach
    /// both, and neither importer's callers ever state one without the other.
    /// </param>
    private readonly record struct Scope(WordDocument Target, string? BaseFolder);

    private static void Import(WordDocument target, MarkdownDocument document, string? baseFolder)
    {
        var scope = new Scope(target, baseFolder);
        foreach (var block in document)
        {
            AppendBlock(scope, block, depth: 0);
        }
    }

    /// <summary>
    /// Adds one block. A list is walked with its own depth so a nested list's items land
    /// one level deeper, which is the model's <c>IndentLevel</c>.
    /// </summary>
    private static void AppendBlock(Scope scope, Block block, int depth)
    {
        switch (block)
        {
            case HeadingBlock heading:
                Emit(scope, CollectRuns(scope, heading.Inline), level: Math.Clamp(heading.Level, 1, 9));
                break;

            case ParagraphBlock paragraph:
                Emit(scope, CollectRuns(scope, paragraph.Inline));
                break;

            // A fenced block is a CodeBlock with a fence around it, so one case answers both.
            // The text is the block's own raw lines — CodeBlockLines is a list Markdig never
            // fills, and its elements carry no content to read.
            case CodeBlock code:
                Emit(scope, new Collected(CodeRuns(code.Lines.ToSlice().ToString()), []));
                break;

            case ThematicBreakBlock:
                scope.Target.AddRule();
                break;

            case ListBlock list:
                AppendList(scope, list, depth);
                break;

            case QuoteBlock quote:
                // The indent a blockquote implies is not stated by the model, and a
                // browser's number is not a document's — so its blocks are read for what
                // they say and not for where they sit. The indent is recorded as lost.
                Record(scope, "markdown/quote: the indent a blockquote implies is not mapped");
                foreach (var child in quote)
                {
                    AppendBlock(scope, child, depth);
                }

                break;

            case Table table:
                AppendTable(scope, table);
                break;

            case HtmlBlock:
                Record(scope, "markdown/html: raw HTML is not mapped, skipped");
                break;
        }
    }

    /// <summary>
    /// Adds a list's items. A nested <see cref="ListBlock"/> is walked from inside the item
    /// it sits in, one level deeper.
    /// </summary>
    private static void AppendList(Scope scope, ListBlock list, int depth)
    {
        foreach (var child in list)
        {
            if (child is not ListItemBlock item)
            {
                continue;
            }

            // Text and runs both, the way the DOCX loader builds one: Text is what the
            // outbound converters state, the runs are what carries its formatting.
            var collected = CollectItem(scope, item);
            var entry = new WordListItem(
                string.Concat(collected.Runs.Select(run => run.Text)), list.IsOrdered)
            {
                IndentLevel = depth,
            };
            entry.SetRuns(collected.Runs);
            scope.Target.AddElement(entry);
            AppendImages(scope, collected.Images);

            foreach (var nested in item.OfType<ListBlock>())
            {
                AppendList(scope, nested, depth + 1);
            }
        }
    }

    /// <summary>
    /// Adds one pipe table. A row that states itself a header makes the table repeat its
    /// first row, which is the only thing the markup's alignment and column definitions have
    /// no model equivalent for.
    /// </summary>
    private static void AppendTable(Scope scope, Table table)
    {
        var word = new WordTable();
        var repeatHeader = false;
        var images = new List<string>();

        foreach (var row in table.OfType<TableRow>())
        {
            repeatHeader |= row.IsHeader;
            word.AddRow(BuildRow(scope, row, images));
        }

        if (repeatHeader)
        {
            word.RepeatHeader();
        }

        scope.Target.AddElement(word);

        // shortcut: a cell's picture cannot be written inside the cell — ToCellImage writes a
        // "[Image]" placeholder — so the cell's pictures follow the table they came from.
        AppendImages(scope, images);
    }

    private static WordRow BuildRow(Scope scope, TableRow row, List<string> images)
    {
        var word = new WordRow();
        var isHeader = row.IsHeader;

        foreach (var cell in row.OfType<TableCell>())
        {
            // The cell states its runs, not one string: a link's target and a span's weight
            // live on the run, and a cell whose elements are populated is what the serializer
            // writes. Text stays too, for a caller reading the cell without its elements.
            var collected = CollectRuns(scope, InlineOf(cell));
            var text = string.Concat(collected.Runs.Select(run => run.Text));

            word.AddCell(entry =>
            {
                entry.Text = text;
                entry.Bold = isHeader;

                if (collected.Runs.TrueForAll(run => string.IsNullOrWhiteSpace(run.Text)))
                {
                    return;
                }

                var paragraph = new WordParagraph { Bold = isHeader };
                foreach (var run in collected.Runs)
                {
                    paragraph.AddRun(run);
                }

                entry.Elements.Add(paragraph);
            });

            images.AddRange(collected.Images);
        }

        return word;
    }

    /// <summary>
    /// The run a code block holds. Whitespace is the content, so the text is carried exactly
    /// as written and the run states nothing but the face.
    /// </summary>
    private static List<WordRun> CodeRuns(string text)
    {
        var runs = new InlineBuffer();
        runs.Add(text, new RunState { FontName = MonospaceFamily });
        return runs.Runs;
    }

    /// <summary>
    /// What one block's inline content held: the runs, and the pictures it named. A picture
    /// is a document element rather than run text, so it cannot travel inside the runs and
    /// is added after the element they belong to.
    /// </summary>
    private readonly record struct Collected(List<WordRun> Runs, List<string> Images);

    /// <summary>
    /// A list item's whole content. A loose item holds more than one block, and one list item
    /// is one paragraph in the model — so the break between them is a line break, which is
    /// what a hard break in a line becomes on the way out.
    /// </summary>
    private static Collected CollectItem(Scope scope, ListItemBlock item)
    {
        var blocks = new List<Collected>();

        foreach (var block in item)
        {
            // A nested list is walked one level deeper by AppendList. Reading its words as
            // this item's would state them twice, and an item that holds nothing but a nested
            // list states nothing of its own.
            if (block is ListBlock)
            {
                continue;
            }

            // A code block is a leaf block too, so it is told apart first: its content is its
            // raw lines rather than an inline. A leaf block stating no inline — raw HTML, a
            // thematic break — is named rather than read as the text it is not, and so is
            // anything else with nowhere to sit in one list item.
            switch (block)
            {
                case CodeBlock code:
                    blocks.Add(new Collected(CodeRuns(code.Lines.ToSlice().ToString()), []));
                    break;

                case LeafBlock { Inline: not null } leaf:
                    blocks.Add(CollectRuns(scope, leaf.Inline));
                    break;

                default:
                    Record(scope, $"markdown/list: a {block.GetType().Name} inside a list item is not mapped, dropped");
                    break;
            }
        }

        // One list item is one paragraph in the model, so the break between the item's own
        // blocks is a line break — what a hard break in a line becomes on the way out. The
        // runs are appended as built: a run restated property by property is a property the
        // restatement can leave out.
        var runs = new InlineBuffer();
        var images = new List<string>();
        foreach (var collected in blocks)
        {
            if (runs.Runs.Count > 0)
            {
                runs.Add("\n", default);
            }

            foreach (var run in collected.Runs)
            {
                runs.AddRun(run);
            }

            images.AddRange(collected.Images);
        }

        return new Collected(runs.Runs, images);
    }

    /// <summary>
    /// The inline content a block holds. A leaf block states it directly; a container — a
    /// table cell — holds it in the leaf blocks below.
    /// </summary>
    private static ContainerInline? InlineOf(Block block)
    {
        if (block is LeafBlock leaf)
        {
            return leaf.Inline;
        }

        if (block is not ContainerBlock container)
        {
            return null;
        }

        // Depth-first in source order, so a list item's own text is found before the nested
        // list it happens to hold.
        foreach (var child in container)
        {
            var found = InlineOf(child);
            if (found is not null)
            {
                return found;
            }
        }

        return null;
    }

    /// <summary>Walks one block's inline content, carrying the formatting each node states.</summary>
    private static Collected CollectRuns(Scope scope, ContainerInline? inline)
    {
        var runs = new InlineBuffer();
        var images = new List<string>();
        CollectInline(scope, runs, images, inline);
        return new Collected(runs.Runs, images);
    }

    private static void CollectInline(Scope scope, InlineBuffer runs, List<string> images, ContainerInline? inline)
    {
        for (var node = inline?.FirstChild; node is not null; node = node.NextSibling)
        {
            AppendInline(scope, runs, images, node, default);
        }
    }

    private static void AppendInline(Scope scope, InlineBuffer runs, List<string> images, Inline node, RunState state)
    {
        switch (node)
        {
            case LiteralInline literal:
                runs.Add(literal.ToString(), state);
                break;

            case CodeInline code:
                runs.Add(code.Content, state with { FontName = MonospaceFamily });
                break;

            case LineBreakInline breakInline:
                // A hard break is a line the source ended; a soft one is a wrap, and a wrap
                // is what the renderer re-flows, so it becomes a space.
                runs.Add(breakInline.IsHard ? "\n" : " ", state);
                break;

            case EmphasisInline emphasis:
                // The delimiters state the weight and the slant, and a nested node composes
                // with them rather than replacing them.
                foreach (var child in ChildrenOf(emphasis))
                {
                    AppendInline(scope, runs, images, child, Compose(state, emphasis));
                }

                break;

            case AutolinkInline autolink:
                // A bare <https://…> in angle brackets: the text and the target are one thing.
                runs.Add(autolink.ToString(), state with { HyperlinkUrl = SafeUrl(autolink.Url) });
                break;

            case LinkInline link:
                AppendLink(scope, runs, images, link, state);
                break;

            case HtmlEntityInline entity:
                runs.Add(entity.Transcoded.ToString(), state);
                break;

            case HtmlInline:
                // Raw HTML in inline position states nothing the model can carry.
                break;
        }
    }

    /// <summary>What one delimiter states: <c>~~</c> a strike, <c>*</c> a slant, <c>**</c> a weight, <c>***</c> both.</summary>
    private static RunState Compose(RunState state, EmphasisInline emphasis) =>
        emphasis.DelimiterChar == '~'
            ? state with { Strike = true }
            : emphasis.DelimiterCount switch
            {
                1 => state with { Italic = true },
                2 => state with { Bold = true },
                _ => state with { Bold = true, Italic = true },
            };

    private static IEnumerable<Inline> ChildrenOf(ContainerInline container)
    {
        for (var node = container.FirstChild; node is not null; node = node.NextSibling)
        {
            yield return node;
        }
    }

    private static string? SafeUrl(string? url) => ImportMapping.IsSafeScheme(url) ? url : null;

    private static void AppendLink(Scope scope, InlineBuffer runs, List<string> images, LinkInline? link, RunState state)
    {
        if (link is null)
        {
            return;
        }

        if (link.IsImage)
        {
            // A picture is a document element, not run text — the same answer the HTML
            // importer gives an <img>.
            images.Add(link.Url ?? string.Empty);
            return;
        }

        // A link's runs carry the URL, so the anchor survives into the paragraph it was
        // written in — the run-level route the HTML importer takes for an <a> in a block.
        var url = SafeUrl(link.Url);
        foreach (var child in ChildrenOf(link))
        {
            AppendInline(scope, runs, images, child, state with { HyperlinkUrl = url });
        }
    }

    /// <summary>
    /// Adds the pictures a block's inline content named, after the element they belong to.
    /// The same two routes out of the markup as an <c>img</c>: a <c>data:</c> URI, or a
    /// scheme-less relative destination beside the input.
    /// </summary>
    private static void AppendImages(Scope scope, List<string> images)
    {
        foreach (var url in images)
        {
            if (!ImportMapping.TryReadImageData(url, scope.BaseFolder, out var data, out var refusal))
            {
                Record(scope, $"markdown/img: {refusal}");
                continue;
            }

            try
            {
                // The bytes decide the format, not the declared mime.
                scope.Target.AddImage(data, WordImage.InferFormat(data));
            }
            catch (ArgumentException)
            {
                Record(scope, "markdown/img: the bytes carry no recognised signature");
            }
        }
    }

    /// <summary>
    /// Adds the runs as one paragraph, at <paramref name="level"/> when the source stated a
    /// heading, then the pictures its inline content named. Whitespace-only content states
    /// nothing and adds nothing.
    /// </summary>
    private static void Emit(Scope scope, Collected collected, int? level = null)
    {
        // A paragraph that holds nothing but a picture states no text, and the picture is a
        // document element rather than run text — so the two are decided separately.
        if (!collected.Runs.TrueForAll(run => string.IsNullOrWhiteSpace(run.Text)))
        {
            var paragraph = new WordParagraph();
            foreach (var run in collected.Runs)
            {
                paragraph.AddRun(run);
            }

            if (level is { } headingLevel)
            {
                paragraph.HeadingLevel = headingLevel;
            }

            scope.Target.AddElement(paragraph);
        }

        AppendImages(scope, collected.Images);
    }

    private static void Record(Scope scope, string issue) => scope.Target.Model.LoadIssues.Add(issue);
}