using FluentDocx.Model;

namespace FluentDocx.Template;

/// <summary>
/// Replaces <c>{{key}}</c> tokens in a document's paragraphs and list items.
/// </summary>
/// <remarks>
/// <para>
/// This layer owns the token <em>syntax</em>; the model owns the <em>mechanics</em>. A
/// paragraph is a sequence of runs and a <c>.docx</c> writer fragments text across them as
/// it likes, so a token can arrive split in two — <see cref="WordParagraph.ReplaceText"/>
/// joins the runs, substitutes and redistributes, and this layer decides what to substitute.
/// </para>
/// <para>
/// It is written against <c>Model/</c>'s public surface, the same surface
/// <c>FluentDocx.Samples</c> uses. If it ever needs anything else, that is a defect in the
/// engine's boundary, not a reason to reach past it.
/// </para>
/// </remarks>
internal static class TokenReplacer
{
    /// <summary>
    /// Replaces every occurrence of <c>{{<paramref name="key"/>}}</c> with
    /// <paramref name="value"/>. A <see langword="null"/> value removes the token.
    /// </summary>
    /// <exception cref="ArgumentNullException">
    /// <paramref name="document"/> or <paramref name="key"/> is <see langword="null"/>.
    /// </exception>
    public static void Replace(WordDocument document, string key, string? value)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(key);

        var token = "{{" + key + "}}";

        foreach (var element in document.Elements)
        {
            switch (element)
            {
                case WordParagraph paragraph:
                    paragraph.ReplaceText(token, value);
                    break;
                case WordListItem item:
                    item.ReplaceText(token, value);
                    break;
            }
        }
    }
}