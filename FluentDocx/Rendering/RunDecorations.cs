using FluentDocx.Model;

namespace FluentDocx.Rendering;

/// <summary>
/// The visual decorations of a span of text, already resolved: what the run stated,
/// weighed against what the paragraph stated, so nothing is left to look up. Geometry
/// ignores these — they change how a span is painted, never where it lands — but they
/// travel with the fragment so the renderer can paint without re-resolving.
/// </summary>
/// <remarks>
/// A <see cref="readonly record struct"/>: comparing two decorations compares their
/// values, which is what lets the line wrapper start a new fragment exactly where the
/// painting would change.
/// </remarks>
/// <param name="Color">The text colour, or null for the default (black).</param>
/// <param name="Underline">Whether the text is underlined.</param>
/// <param name="UnderlineStyle">How the underline is drawn; <see cref="WordUnderline.None"/> when there is none.</param>
/// <param name="Strike">Whether the text is struck through.</param>
/// <param name="DoubleStrike">Whether the strike is drawn as two lines.</param>
/// <param name="Highlight">The highlight colour behind the text, or null for none.</param>
internal readonly record struct RunDecorations(
    WordColor? Color,
    bool Underline,
    WordUnderline UnderlineStyle,
    bool Strike,
    bool DoubleStrike,
    WordHighlight? Highlight)
{
    /// <summary>No decoration at all: the default every unresolved span carries.</summary>
    public static RunDecorations None { get; } =
        new(null, false, WordUnderline.None, false, false, null);
}