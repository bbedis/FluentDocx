using FluentDocx.Model;

namespace FluentDocx.Rendering;

/// <summary>
/// Turns the model's nullable formatting statements into the settled answers the
/// renderer consumes: a run refines its paragraph, the paragraph refines its style
/// (or the convention a heading level implies), and the style refines the engine's
/// default. One place owns the chain, so every consumer resolves the same way.
/// </summary>
/// <remarks>
/// The heading convention is the one the QuestPDF path shipped — bold at
/// <c>max(12, 22 − level)</c> — kept so the two PDF engines agree while both exist;
/// Word's built-in heading styles are not in the model on this branch (the loader
/// does not read <c>styles.xml</c> yet), so a loaded document whose heading style is
/// defined in the package resolves through its named style instead, which is the
/// fidelity path.
/// </remarks>
internal static class RunResolver
{
    /// <summary>
    /// The font size a run resolves to when nothing in the chain states one — Word's
    /// built-in Normal for a <c>.docx</c> that states no styles is 11 pt, so the PDF
    /// resolves to the same size Word would show.
    /// </summary>
    public const double DefaultFontSizePt = 11.0;

    /// <summary>
    /// The family a run resolves to when nothing states one — Word's built-in Normal
    /// family. A machine without it substitutes (recorded, not silent), the way Word's
    /// own substitution tables do internally.
    /// </summary>
    public const string DefaultFontFamilyName = "Calibri";

    /// <summary>The smallest size a heading level resolves to.</summary>
    public const double HeadingMinFontSizePt = 12.0;

    /// <summary>The size a heading level implies under the QuestPDF-path convention.</summary>
    /// <param name="level">The heading level, 1–9.</param>
    /// <returns>The implied size in points.</returns>
    public static double HeadingFontSize(int level) =>
        Math.Max(HeadingMinFontSizePt, 22.0 - level);

    /// <summary>
    /// Resolves the formatting a paragraph's runs start from: its named style when it
    /// names one that is registered, else the convention its heading level implies,
    /// else nothing at all.
    /// </summary>
    /// <param name="paragraph">The paragraph whose style or heading level is read.</param>
    /// <param name="styles">The registered styles, keyed by name.</param>
    /// <returns>The base formatting the paragraph's runs refine.</returns>
    public static BaseFormatting ResolveBase(
        WordParagraph paragraph, IReadOnlyDictionary<string, WordStyle> styles)
    {
        ArgumentNullException.ThrowIfNull(paragraph);
        ArgumentNullException.ThrowIfNull(styles);

        if (!string.IsNullOrEmpty(paragraph.StyleName) &&
            styles.TryGetValue(paragraph.StyleName, out var style))
        {
            return new BaseFormatting(
                Bold: style.Bold ?? false,
                Italic: style.Italic ?? false,
                FontSize: style.FontSize,
                FontName: string.IsNullOrEmpty(style.FontName) ? null : style.FontName,
                Color: style.Color,
                Alignment: style.Alignment);
        }

        if (paragraph.HeadingLevel is int level)
        {
            return new BaseFormatting(
                Bold: true,
                Italic: false,
                FontSize: HeadingFontSize(level),
                FontName: null,
                Color: null,
                Alignment: null);
        }

        return new BaseFormatting(
            Bold: false, Italic: false, FontSize: null, FontName: null, Color: null, Alignment: null);
    }

    /// <summary>
    /// Resolves one run against its paragraph and the paragraph's base: every value
    /// the run states wins, then the paragraph, then the base, then the engine's
    /// default.
    /// </summary>
    /// <param name="run">The run to resolve.</param>
    /// <param name="paragraph">The paragraph the run belongs to.</param>
    /// <param name="baseFormatting">What the paragraph's style or heading level states.</param>
    /// <returns>The settled run.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="run"/> or <paramref name="paragraph"/> is null.</exception>
    public static ResolvedRun Resolve(WordRun run, WordParagraph paragraph, BaseFormatting baseFormatting)
    {
        ArgumentNullException.ThrowIfNull(run);
        ArgumentNullException.ThrowIfNull(paragraph);

        return Resolve(
            run,
            paragraph.Bold, paragraph.Italic, paragraph.FontSize, paragraph.FontName,
            paragraph.Color, paragraph.Underline, paragraph.UnderlineStyle, paragraph.Strike,
            paragraph.DoubleStrike, paragraph.Highlight, paragraph.CharacterSpacing,
            paragraph.VerticalText,
            baseFormatting);
    }

    /// <summary>
    /// Resolves one run against the base alone. Content that is not a
    /// <see cref="WordParagraph"/> — a list item's runs included — has no paragraph of its
    /// own to refine it, so the base the load read is the whole chain beneath the run.
    /// </summary>
    /// <param name="run">The run to resolve.</param>
    /// <param name="baseFormatting">What the layers beneath the run state.</param>
    /// <returns>The settled run.</returns>
    /// <exception cref="ArgumentNullException"><paramref name="run"/> is null.</exception>
    public static ResolvedRun Resolve(WordRun run, BaseFormatting baseFormatting)
    {
        ArgumentNullException.ThrowIfNull(run);

        return Resolve(
            run, null, null, null, null, null, null, null, null, null, null, null, null,
            baseFormatting);
    }

    /// <summary>
    /// The one resolution: every value the run states wins, then the paragraph, then the
    /// base, then the engine's default. Both entry points above reach it — a paragraph
    /// brings its own statements, other content brings none.
    /// </summary>
    private static ResolvedRun Resolve(
        WordRun run, bool? bold, bool? italic, double? fontSize, string? fontName,
        WordColor? color, bool? underline, WordUnderline? underlineStyle, bool? strike,
        bool? doubleStrike, WordHighlight? highlight, double? characterSpacing,
        WordVerticalTextAlignment? verticalText, BaseFormatting baseFormatting)
    {
        bool underlined = (run.Underline ?? underline) is true;
        WordUnderline? statedStyle = run.UnderlineStyle ?? underlineStyle;

        return new ResolvedRun
        {
            Text = run.Text ?? string.Empty,
            Font = new FontSpec(
                FamilyName: FirstStatedFamily(run.FontName, fontName, baseFormatting.FontName),
                // A false statement is not a statement: the .docx writer emits w:b only
                // when the answer is true, so Word never sees a "not bold" and inherits
                // the style's instead. The first non-null statement answers — and when
                // that answer is false, the style still gets its say — or every styled
                // paragraph built through AddParagraph would lose its style.
                Bold: ((run.Bold ?? bold) is true) || baseFormatting.Bold,
                Italic: ((run.Italic ?? italic) is true) || baseFormatting.Italic,
                SizePt: run.FontSize ?? fontSize ?? baseFormatting.FontSize ?? DefaultFontSizePt,
                Tracking: (run.CharacterSpacing ?? characterSpacing) ?? 0),
            VerticalText = run.VerticalText ?? verticalText,
            Decorations = new RunDecorations(
                Color: run.Color ?? color ?? baseFormatting.Color,
                Underline: underlined,
                UnderlineStyle: statedStyle ?? (underlined ? WordUnderline.Single : WordUnderline.None),
                Strike: (run.Strike ?? strike) is true,
                DoubleStrike: (run.DoubleStrike ?? doubleStrike) is true,
                Highlight: run.Highlight ?? highlight),
        };
    }

    /// <summary>
    /// The first family that is actually stated — an empty string is "did not say",
    /// the same reading <see cref="Serialization.RunPropertyMapper"/> uses for the
    /// <c>.docx</c> path.
    /// </summary>
    private static string? FirstStatedFamily(string? runFamily, string? paragraphFamily, string? baseFamily)
    {
        if (!string.IsNullOrEmpty(runFamily)) return runFamily;
        if (!string.IsNullOrEmpty(paragraphFamily)) return paragraphFamily;
        return string.IsNullOrEmpty(baseFamily) ? DefaultFontFamilyName : baseFamily;
    }

    /// <summary>
    /// The formatting a paragraph's runs start from, before the runs refine it: what
    /// the paragraph's style (or heading level) states, with nothing stated meaning
    /// "the run and the paragraph decide".
    /// </summary>
    /// <param name="Bold">Whether the base is bold.</param>
    /// <param name="Italic">Whether the base is italic.</param>
    /// <param name="FontSize">The base size in points, or null when unstated.</param>
    /// <param name="FontName">The base family, or null when unstated.</param>
    /// <param name="Color">The base colour, or null when unstated.</param>
    /// <param name="Alignment">The alignment the style states, or null when unstated.</param>
    internal readonly record struct BaseFormatting(
        bool Bold, bool Italic, double? FontSize, string? FontName, WordColor? Color,
        WordAlignment? Alignment);
}