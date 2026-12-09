using FluentDocx.Model;

namespace FluentDocx.Rendering;

/// <summary>
/// One run of text whose formatting has been resolved: the run's own statements have
/// been weighed against the paragraph's and the paragraph's against the style's, so
/// what is left is a settled answer rather than a chain of nullable lookups.
/// </summary>
/// <remarks>
/// The model keeps every formatting value nullable so that "the run did not say" stays
/// distinguishable from "the run said no". That distinction is a *resolution* concern;
/// by the time text reaches <see cref="TextLineLayout"/> there is nothing left to
/// resolve, and a resolver that handed out nullables would push the same question onto
/// every consumer. This type is the answer.
/// </remarks>
internal sealed class ResolvedRun
{
    /// <summary>The text of the run. Empty is valid.</summary>
    public string Text { get; init; } = string.Empty;

    /// <summary>The font the text is set in, at its final size.</summary>
    public FontSpec Font { get; init; }

    /// <summary>
    /// Where the text sits relative to the line. <see langword="null"/> means normal,
    /// which is also what <see cref="WordVerticalTextAlignment.Normal"/> resolves to.
    /// </summary>
    public WordVerticalTextAlignment? VerticalText { get; init; }

    /// <summary>
    /// The resolved decorations — colour, underline, strike and highlight — after the
    /// run's statements have been weighed against the paragraph's and the style's.
    /// </summary>
    public RunDecorations Decorations { get; init; }
}