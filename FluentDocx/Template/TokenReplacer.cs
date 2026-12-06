using FluentDocx.Model;

namespace FluentDocx.Template;

/// <summary>
/// Replaces <c>{{key}}</c> tokens in a document's paragraphs.
/// </summary>
/// <remarks>
/// <para>
/// A paragraph is a sequence of runs, and a <c>.docx</c> writer is free to fragment text
/// across as many <c>&lt;w:r&gt;</c> elements as it likes — so a token can arrive split in two.
/// This joins the runs, substitutes, then hands the text back out across the original spans.
/// That is what makes replacement work wherever the fragmentation happened to land.
/// </para>
/// <para>
/// Only run text changes. Formatting stays on the run it was on, so a token inside a bold
/// span is replaced by bold text and the surrounding runs keep their own formatting.
/// </para>
/// </remarks>
internal static class TokenReplacer
{
    /// <summary>
    /// Replaces every occurrence of <c>{{<paramref name="key"/>}}</c> with
    /// <paramref name="value"/>. A <see langword="null"/> value removes the token.
    /// </summary>
    /// <exception cref="ArgumentNullException">
    /// <paramref name="model"/> or <paramref name="key"/> is <see langword="null"/>.
    /// </exception>
    public static void Replace(DocumentModel model, string key, string? value)
    {
        ArgumentNullException.ThrowIfNull(model);
        ArgumentNullException.ThrowIfNull(key);

        var token = "{{" + key + "}}";
        var replacement = value ?? string.Empty;

        foreach (var element in model.Elements)
        {
            if (element is not WordParagraph paragraph)
                continue;

            // A paragraph's Text is its first run, so a single-run paragraph also sees the
            // substitution through the property — keep both views of the text in step.
            if (!string.IsNullOrEmpty(paragraph.Text) && paragraph.Text.Contains(token))
                paragraph.Text = paragraph.Text.Replace(token, replacement);

            ReplaceAcrossRuns(paragraph, token, replacement);
        }
    }

    /// <summary>
    /// Substitutes within one paragraph's runs, then redistributes the substituted text
    /// back across the same spans, proportionally.
    /// </summary>
    private static void ReplaceAcrossRuns(WordParagraph paragraph, string token, string replacement)
    {
        var runs = paragraph.RunSpans.ToList();
        var combined = string.Concat(runs.Select(r => r.Text));
        if (!combined.Contains(token))
            return;

        var replaced = combined.Replace(token, replacement);

        var index = 0;
        foreach (var run in runs)
        {
            var span = Math.Min(replaced.Length - index, run.Text.Length);
            if (span > 0)
            {
                run.Text = replaced.Substring(index, span);
                index += span;
            }
            else
            {
                run.Text = string.Empty;
            }
        }

        // A substitution can lengthen the text past what the original spans covered;
        // whatever is left over belongs to the last run.
        if (index < replaced.Length && runs.Count > 0)
            runs[runs.Count - 1].Text += replaced.Substring(index);
    }
}