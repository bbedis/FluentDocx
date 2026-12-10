namespace FluentDocx.Model;

/// <summary>
/// The document defaults a package states under <c>w:docDefaults</c>: the paragraph
/// spacing and the run size a paragraph or a run inherits before its own properties are
/// read. Lengths are in points, the model's unit convention; a null field means the
/// package stated none.
/// </summary>
/// <remarks>
/// <para>
/// A model loaded from a package always carries one, because an empty statement is a
/// statement. Without it a round-trip re-saves a document whose <c>w:pPrDefault</c> is
/// empty under the spacing Word's template states, and every paragraph comes back
/// carrying space the source never gave it.
/// </para>
/// <para>
/// The loader still bakes the inherited spacing into each paragraph as it reads it, so
/// the two agree rather than compete: a paragraph's own statement wins in Word, and the
/// paragraph carries exactly what the inherited one said.
/// </para>
/// </remarks>
/// <param name="SpacingBeforePt">Space above the paragraph, or null.</param>
/// <param name="SpacingAfterPt">Space below the paragraph, or null.</param>
/// <param name="LineSpacing">
/// The line spacing — a multiple of single spacing under an auto rule, a height in
/// points under Exactly/AtLeast — or null.
/// </param>
/// <param name="LineSpacingRule">The rule stated with <see cref="LineSpacing"/>, or null.</param>
/// <param name="FontSizePt">The run size in points, or null.</param>
internal sealed record DocumentDefaults(
    double? SpacingBeforePt,
    double? SpacingAfterPt,
    double? LineSpacing,
    WordLineSpacingRule? LineSpacingRule,
    double? FontSizePt);