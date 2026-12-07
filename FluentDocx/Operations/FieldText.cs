using FluentDocx.Model;

namespace FluentDocx.Operations;

/// <summary>
/// The text a <see cref="WordField"/> converts to when the model is rendered as text —
/// HTML, Markdown. Shared by both converters so the two agree on what a field becomes.
/// </summary>
/// <remarks>
/// The mapping mirrors <c>QuestPdfExporter</c>'s field rendering: page-dependent fields
/// become literal placeholders (there is no page to count in text), date and time resolve
/// now, and every other kind renders as <c>[KIND]</c>. A field that cached a result
/// (<see cref="WordField.DisplayResult"/>) uses it where the kind has no placeholder of
/// its own.
/// </remarks>
internal static class FieldText
{
    /// <summary>Renders the field as text.</summary>
    public static string Of(WordField field)
    {
        ArgumentNullException.ThrowIfNull(field);

        // A hyperlink field caches its URL as the display result — the PDF path
        // renders it; so do these.
        if (field.Kind == WordFieldKind.Hyperlink && !string.IsNullOrEmpty(field.DisplayResult))
            return field.DisplayResult;

        return Placeholder(field.Kind);
    }

    /// <summary>The placeholder for a field kind — shared with header/footer field items.</summary>
    public static string Placeholder(WordFieldKind kind) => kind switch
    {
        WordFieldKind.Page => "[PAGE]",
        WordFieldKind.NumPages => "[NUMPAGES]",
        WordFieldKind.Date => DateTime.UtcNow.ToString("yyyy-MM-dd"),
        WordFieldKind.Time => DateTime.UtcNow.ToString("HH:mm"),
        WordFieldKind.Author => "[AUTHOR]",
        WordFieldKind.Template => "[TEMPLATE]",
        WordFieldKind.Hyperlink => "[HYPERLINK]",
        _ => $"[{kind}]",
    };
}