namespace FluentDocx.Model;

/// <summary>
/// How <see cref="WordParagraph.LineSpacing"/> is read, emitted as
/// <c>w:spacing</c>'s <c>w:lineRule</c>. The set mirrors what python-docx's
/// <c>WD_LINE_SPACING</c> offers and what OOXML can express.
/// </summary>
/// <remarks>
/// <para>
/// The rule changes the <em>unit</em> of <see cref="WordParagraph.LineSpacing"/>:
/// under <see cref="Single"/> and <see cref="Multiple"/> it is a multiple of
/// single spacing (emitted in 240ths of a line, <c>lineRule="auto"</c>); under
/// <see cref="Exactly"/> and <see cref="AtLeast"/> it is a height in points
/// (emitted in twips). This is the same dual meaning python-docx's
/// <c>line_spacing</c> carries — a float is a multiple, a <c>Length</c> is a
/// height — made explicit by the rule.
/// </para>
/// <para>
/// <see langword="null"/> (no rule stated) keeps the multiple reading, which is
/// what D3.2 shipped.
/// </para>
/// </remarks>
public enum WordLineSpacingRule
{
    /// <summary>Single spacing — one line, <c>line=240</c>, <c>lineRule="auto"</c>.</summary>
    Single,

    /// <summary>A multiple of single spacing — <c>line=240 × LineSpacing</c>, <c>lineRule="auto"</c>.</summary>
    Multiple,

    /// <summary>An exact height in points — <c>line=LineSpacing × 20</c>, <c>lineRule="exact"</c>.</summary>
    Exactly,

    /// <summary>A minimum height in points — <c>line=LineSpacing × 20</c>, <c>lineRule="atLeast"</c>.</summary>
    AtLeast,
}