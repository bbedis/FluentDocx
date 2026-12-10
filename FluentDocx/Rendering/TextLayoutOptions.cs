using FluentDocx.Model;

namespace FluentDocx.Rendering;

/// <summary>
/// The box a paragraph's text is laid out in, and the rules for laying it out: the
/// usable width once the indents are taken, the alignment of each line within it, the
/// line-spacing rule and the tab stops.
/// </summary>
/// <remarks>
/// A record, so a caller that wants one paragraph's rules with one value changed writes
/// <c>options with { LineSpacing = 1.5 }</c> rather than restating all of them.
/// </remarks>
public sealed record TextLayoutOptions
{
    /// <summary>The width available to a line of text, in points, before indents.</summary>
    public double Width { get; init; }

    /// <summary>The space left of the text, in points, on every line.</summary>
    public double LeftIndent { get; init; }

    /// <summary>The space right of the text, in points, on every line.</summary>
    public double RightIndent { get; init; }

    /// <summary>
    /// How far the paragraph's <em>first</em> line is indented past
    /// <see cref="LeftIndent"/>, in points. Null means the paragraph did not say.
    /// </summary>
    public double? FirstLineIndent { get; init; }

    /// <summary>How each line sits within the available width. Default left.</summary>
    public WordAlignment Alignment { get; init; } = WordAlignment.Left;

    /// <summary>
    /// The line spacing value, in the units <see cref="LineSpacingRule"/> gives it.
    /// Null means the paragraph did not say and single spacing applies.
    /// </summary>
    public double? LineSpacing { get; init; }

    /// <summary>
    /// How <see cref="LineSpacing"/> is read. Null means the multiple reading.
    /// </summary>
    public WordLineSpacingRule? LineSpacingRule { get; init; }

    /// <summary>
    /// The paragraph's tab stops in points. Empty means Word's default grid
    /// (<see cref="TextLineLayout.DefaultTabIntervalPt"/>).
    /// </summary>
    public IReadOnlyList<WordTabStop> TabStops { get; init; } = [];

    /// <summary>
    /// The paragraph mark's face, for a paragraph that carries no ink at all: an empty
    /// paragraph still stands at one line of it — Word's rule — under the spacing rules
    /// above. Null keeps a text-less line at zero height.
    /// </summary>
    internal FontSpec? EmptyLineFont { get; init; }
}