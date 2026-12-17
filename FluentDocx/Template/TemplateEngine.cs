using System.Collections;
using System.Globalization;
using System.Text.RegularExpressions;
using FluentDocx.Model;

namespace FluentDocx.Template;

/// <summary>
/// Expands <c>{{#each}}</c> and <c>{{#if}}</c> blocks and resolves <c>{{Token}}</c> values
/// from a data object.
/// </summary>
/// <remarks>
/// <para>
/// A block is paragraph-level: <c>{{#each Rows}}</c> and <c>{{/each}}</c> each sit on a
/// paragraph of their own, and those marker paragraphs are consumed. The body between them
/// is repeated or dropped. Nesting is resolved by recursion, so an <c>{{#if}}</c> inside an
/// <c>{{#each}}</c> is evaluated once per item, against that item.
/// </para>
/// <para>
/// A token binds by property name through <see cref="TemplateScope"/>, innermost first. A
/// token whose name nothing declares is <em>left in place</em> rather than blanked, so an
/// unbound name stays visible in the output instead of disappearing silently.
/// </para>
/// <para>
/// An opener with no matching closer is likewise left alone. Dropping it would hide a typo
/// in the template behind a document that looks filled.
/// </para>
/// </remarks>
internal static class TemplateEngine
{
    private static readonly Regex EachOpen = new(
        @"{{\s*#each\s+(?<name>[A-Za-z_][A-Za-z0-9_]*)\s*}}", RegexOptions.Compiled);

    private static readonly Regex EachClose = new(@"{{\s*/each\s*}}", RegexOptions.Compiled);

    private static readonly Regex IfOpen = new(
        @"{{\s*#if\s+(?<name>[A-Za-z_][A-Za-z0-9_]*)\s*}}", RegexOptions.Compiled);

    private static readonly Regex IfClose = new(@"{{\s*/if\s*}}", RegexOptions.Compiled);

    private static readonly Regex Token = new(
        @"{{\s*(?<name>[A-Za-z_][A-Za-z0-9_]*)\s*}}", RegexOptions.Compiled);

    private enum BlockKind
    {
        Each,
        If,
    }

    private readonly record struct Block(BlockKind Kind, string Name);

    /// <summary>
    /// Reports what <paramref name="document"/> contains — the tokens it binds, the loops it
    /// repeats over and the conditionals it tests — so a caller can check its data before
    /// rendering rather than after.
    /// </summary>
    public static TemplateSchema Inspect(WordDocument document)
    {
        ArgumentNullException.ThrowIfNull(document);

        var tokens = new List<string>();
        var loops = new List<string>();
        var conditionals = new List<string>();

        foreach (var element in document.Elements)
        {
            // Blocks are paragraph-level; a list item states tokens only.
            string text = element switch
            {
                WordParagraph paragraph => paragraph.FullText,
                WordListItem item => item.FullText,
                _ => string.Empty,
            };
            if (text.Length == 0)
                continue;

            if (element is WordParagraph)
            {
                foreach (Match match in EachOpen.Matches(text))
                    Add(loops, match.Groups["name"].Value);

                foreach (Match match in IfOpen.Matches(text))
                    Add(conditionals, match.Groups["name"].Value);
            }

            foreach (Match match in Token.Matches(text))
                Add(tokens, match.Groups["name"].Value);
        }

        return new TemplateSchema(tokens, loops, conditionals);
    }

    /// <summary>Adds <paramref name="name"/> to <paramref name="list"/> unless it is already there.</summary>
    private static void Add(List<string> list, string name)
    {
        if (!list.Contains(name))
            list.Add(name);
    }

    /// <summary>
    /// Expands the blocks in <paramref name="elements"/> and resolves their tokens against
    /// <paramref name="data"/>. Cloning goes back through <paramref name="document"/>, so
    /// this layer never names a model type.
    /// </summary>
    public static IReadOnlyList<WordElement> Expand(
        WordDocument document, IReadOnlyList<WordElement> elements, object data)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(elements);
        ArgumentNullException.ThrowIfNull(data);

        return ExpandBlocks(document, elements, new TemplateScope(data));
    }

    private static List<WordElement> ExpandBlocks(
        WordDocument document, IReadOnlyList<WordElement> elements, TemplateScope scope)
    {
        var result = new List<WordElement>();

        for (var i = 0; i < elements.Count; i++)
        {
            // A list item carries tokens but never opens a block — blocks are
            // paragraph-level — so it resolves and moves on.
            if (elements[i] is WordListItem listItem)
            {
                result.Add(ResolveTokens(listItem, scope));
                continue;
            }

            if (elements[i] is not WordParagraph paragraph)
            {
                result.Add(elements[i]);
                continue;
            }

            var block = OpenBlock(paragraph.FullText);

            if (block is null)
            {
                result.Add(ResolveTokens(paragraph, scope));
                continue;
            }

            var close = FindClose(elements, i + 1, block.Value.Kind);
            if (close < 0)
            {
                result.Add(ResolveTokens(paragraph, scope));
                continue;
            }

            var body = elements.Skip(i + 1).Take(close - i - 1).ToList();

            if (block.Value.Kind == BlockKind.Each)
            {
                // A fresh clone per repetition. Expanding the same paragraphs in place would
                // fill the first one and leave the token gone for the rest, so every
                // repetition would carry the first item's value.
                foreach (var item in Items(scope, block.Value.Name))
                    result.AddRange(ExpandBlocks(
                        document, document.CloneElements(body), scope.Push(item)));
            }
            else if (IsTruthy(scope, block.Value.Name))
            {
                result.AddRange(ExpandBlocks(document, document.CloneElements(body), scope));
            }

            // The closing marker is consumed; the loop's own increment steps past it.
            i = close;
        }

        return result;
    }

    /// <summary>The block this paragraph opens, or <see langword="null"/> if it opens none.</summary>
    private static Block? OpenBlock(string text)
    {
        var each = EachOpen.Match(text);
        var conditional = IfOpen.Match(text);

        if (each.Success && (!conditional.Success || each.Index <= conditional.Index))
            return new Block(BlockKind.Each, each.Groups["name"].Value);

        return conditional.Success
            ? new Block(BlockKind.If, conditional.Groups["name"].Value)
            : null;
    }

    /// <summary>
    /// The index of the paragraph closing the block opened before <paramref name="start"/>,
    /// or <see langword="-1"/> if there is none. Nested openers of the same kind are counted,
    /// so the match is the outermost one.
    /// </summary>
    private static int FindClose(IReadOnlyList<WordElement> elements, int start, BlockKind kind)
    {
        var depth = 0;

        for (var i = start; i < elements.Count; i++)
        {
            if (elements[i] is not WordParagraph paragraph)
                continue;

            var text = paragraph.FullText;
            var opens = Count(kind == BlockKind.Each ? EachOpen : IfOpen, text);
            var closes = Count(kind == BlockKind.Each ? EachClose : IfClose, text);

            depth += opens;
            if (closes > 0)
            {
                depth -= closes;
                if (depth <= 0)
                    return i;
            }
        }

        return -1;
    }

    private static int Count(Regex pattern, string text) => pattern.Matches(text).Count;

    /// <summary>The items <c>{{#each}}</c> should repeat over. Empty when the name is unbound or is not a collection.</summary>
    private static List<object> Items(TemplateScope scope, string name)
    {
        if (!scope.TryGet(name, out var value) || value is null or string)
            return [];

        return value is IEnumerable enumerable
            ? enumerable.Cast<object>().ToList()
            : [];
    }

    /// <summary>
    /// Whether <c>{{#if}}</c> keeps its block. <see langword="null"/>, <see langword="false"/>
    /// and the empty string are falsy; anything else is truthy.
    /// </summary>
    private static bool IsTruthy(TemplateScope scope, string name)
    {
        if (!scope.TryGet(name, out var value))
            return false;

        return value switch
        {
            null => false,
            bool flag => flag,
            string text => text.Length > 0,
            _ => true,
        };
    }

    /// <summary>
    /// Resolves every bound token in a paragraph or a list item. Unbound names are left
    /// alone, so the output shows what did not fill.
    /// </summary>
    private static WordElement ResolveTokens(WordElement element, TemplateScope scope)
    {
        var text = element switch
        {
            WordParagraph paragraph => paragraph.FullText,
            WordListItem item => item.FullText,
            _ => null,
        };
        if (text is null)
            return element;

        foreach (Match match in Token.Matches(text))
        {
            var name = match.Groups["name"].Value;
            if (scope.TryGet(name, out var value))
            {
                var replacement = Format(value);
                switch (element)
                {
                    case WordParagraph paragraph:
                        paragraph.ReplaceText(match.Value, replacement);
                        break;
                    case WordListItem listItem:
                        listItem.ReplaceText(match.Value, replacement);
                        break;
                }
            }
        }

        return element;
    }

    private static string Format(object? value) => value switch
    {
        null => string.Empty,
        IFormattable formattable => formattable.ToString(null, CultureInfo.InvariantCulture),
        _ => value.ToString() ?? string.Empty,
    };
}