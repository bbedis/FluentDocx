namespace FluentDocx.Serialization;

using FluentDocx.Model;

/// <summary>One piece of text a redactor may clear: what it reads as, and how it is replaced.</summary>
/// <remarks>
/// <para>
/// A paragraph or bullet is matched on its whole text (every run joined) and the replacement
/// lands on its first run, the rest emptied — the text survives, and what remains reads as one
/// span carrying that first run's formatting.
/// </para>
/// <para>
/// The collapse is the security-correct half of the trade and it is not negotiable: a secret
/// split across two runs is caught here and would be missed by redacting each run on its own.
/// What it costs is visible — the text that survives a <c>RegexRedactor</c> pass takes the
/// first run's weight and colour rather than each span's own, because the replacement is one
/// string and no run boundary can be read back out of it. Preserving both would need a redactor
/// that replaces spans rather than whole carriers, which is a different contract.
/// </para>
/// </remarks>
internal sealed record RedactionTarget(string Text, Action<string> Set);

/// <summary>
/// Enumerates every piece of visible text in a document, for the <see cref="IDocxRedactor"/>
/// implementations: paragraphs and bullets (runs included), table cells with nested tables,
/// header and footer spans (document-global and per section), footnotes, endnotes, comments,
/// content controls, revisions, hyperlink labels and the watermark.
/// </summary>
/// <remarks>
/// Before this walker existed the redactors looked at top-level paragraphs and bullets only,
/// so a secret in a table cell, a header or a footnote survived <c>Redact()</c> untouched.
/// A cell whose <see cref="WordCell.Elements"/> are populated is recursed into and its legacy
/// <see cref="WordCell.Text"/> ignored — the same rule the serializer writes by.
/// </remarks>
internal static class RedactionScope
{
    /// <summary>Every text carrier in <paramref name="document"/>, in document order.</summary>
    public static IEnumerable<RedactionTarget> Carriers(WordDocument document)
    {
        ArgumentNullException.ThrowIfNull(document);

        foreach (var element in document.Elements)
            foreach (var target in CarriersOf(element))
                yield return target;

        foreach (var target in PageContentTargets(document.Model.HeaderContent))
            yield return target;
        foreach (var target in PageContentTargets(document.Model.FooterContent))
            yield return target;

        if (document.Model.Watermark is { Text: { Length: > 0 } } watermark)
            yield return new RedactionTarget(watermark.Text, value => watermark.Text = value);
    }

    private static IEnumerable<RedactionTarget> CarriersOf(WordElement element)
    {
        switch (element)
        {
            case WordParagraph paragraph:
                yield return new RedactionTarget(paragraph.FullText, value =>
                {
                    paragraph.Text = value;
                    foreach (var run in paragraph.Runs.Skip(1))
                        run.Text = string.Empty;
                });
                break;

            case WordListItem item:
                yield return new RedactionTarget(item.FullText, value =>
                {
                    item.Text = value;

                    // The serializer writes an item's runs when it has any and its Text only
                    // when it has none, so setting Text alone would leave the secret in the
                    // written document for a run-backed item.
                    foreach (var (run, index) in item.Runs.Select((run, index) => (run, index)))
                        run.Text = index == 0 ? value : string.Empty;
                });
                break;

            case WordTable table:
                foreach (var row in table.Rows)
                    foreach (var cell in row.Cells)
                        foreach (var target in CellTargets(cell))
                            yield return target;
                break;

            case WordSection section:
                foreach (var target in PageContentTargets(section.HeaderContent))
                    yield return target;
                foreach (var target in PageContentTargets(section.FooterContent))
                    yield return target;
                break;

            case WordFootnote footnote when footnote.Text.Length > 0:
                yield return new RedactionTarget(footnote.Text, value => footnote.Text = value);
                break;

            case WordEndnote endnote when endnote.Text.Length > 0:
                yield return new RedactionTarget(endnote.Text, value => endnote.Text = value);
                break;

            case WordComment comment when comment.Text.Length > 0:
                yield return new RedactionTarget(comment.Text, value => comment.Text = value);
                break;

            case WordContentControl control when control.Text.Length > 0:
                yield return new RedactionTarget(control.Text, value => control.Text = value);
                break;

            case WordRevision revision when revision.Text.Length > 0:
                yield return new RedactionTarget(revision.Text, value => revision.Text = value);
                break;

            case WordHyperlink hyperlink when hyperlink.Text.Length > 0:
                yield return new RedactionTarget(hyperlink.Text, value => hyperlink.Text = value);
                break;
        }
    }

    private static IEnumerable<RedactionTarget> CellTargets(WordCell cell)
    {
        if (cell.Elements.Count > 0)
        {
            foreach (var element in cell.Elements)
                foreach (var target in CarriersOf(element))
                    yield return target;
        }
        else if (cell.Text.Length > 0)
        {
            yield return new RedactionTarget(cell.Text, value => cell.Text = value);
        }
    }

    private static IEnumerable<RedactionTarget> PageContentTargets(WordPageContent? content)
    {
        if (content is null)
            yield break;

        for (var i = 0; i < content.Items.Count; i++)
        {
            if (content.Items[i] is WordTextItem { Text: { Length: > 0 } } item)
            {
                var index = i;
                yield return new RedactionTarget(item.Text,
                    value => content.Items[index] = new WordTextItem(value));
            }
        }
    }
}