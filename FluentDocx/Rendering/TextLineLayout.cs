using System.Text;
using FluentDocx.Model;

namespace FluentDocx.Rendering;

/// <summary>
/// Wraps a paragraph's runs into laid-out lines: the geometry Word would produce for the
/// same text, box and font — where each line breaks, how tall it is, where a tab lands.
/// </summary>
/// <remarks>
/// <para>
/// The engine measures through <see cref="ITextMeasurer"/> and never touches a canvas, so
/// the wrapping rules are testable exactly and the same geometry feeds a PDF page and an
/// <c>SKSurface</c> preview alike.
/// </para>
/// <para>
/// <b>The wrapping rule.</b> Word breaks a line at the last space that fits; a word that
/// cannot fit on an empty line is broken between characters instead. Spaces that fall at
/// a break are dropped, so a wrapped line never starts late.
/// </para>
/// <para>
/// <b>The shaped advance.</b> Every advance is the shaped width of the text the renderer
/// will draw: a fragment's characters advance by the marginal prefix advances of the
/// fragment's text, which telescope to the fragment's whole shaped width — kerning and
/// ligatures included — so the geometry and the ink agree to the glyph. A shaping run
/// ends where a fragment does (a font or painting change) and where a word does (a
/// space, tab or break), which is where Word's own shaper ends its runs.
/// </para>
/// </remarks>
internal sealed class TextLineLayout
{
    /// <summary>
    /// Word's default tab interval when a paragraph states no tab stops: half an inch.
    /// </summary>
    public const double DefaultTabIntervalPt = 36.0;

    /// <summary>
    /// The fraction of the parent's size Word renders super/subscript text at. A stated
    /// constant rather than a font metric: Word derives it from the font, and until the
    /// measurer exposes metrics the constant is the honest approximation.
    /// </summary>
    public const double ScriptScale = 0.65;

    /// <summary>How far a superscript rises, as a fraction of the parent's em.</summary>
    public const double SuperscriptEm = 1.0 / 3.0;

    /// <summary>How far a subscript drops, as a fraction of the parent's em.</summary>
    public const double SubscriptEm = 1.0 / 5.0;

    private readonly ITextMeasurer _measurer;

    /// <summary>
    /// Creates a layout engine that measures text through <paramref name="measurer"/>.
    /// </summary>
    /// <param name="measurer">The text engine to measure against.</param>
    /// <exception cref="ArgumentNullException"><paramref name="measurer"/> is null.</exception>
    public TextLineLayout(ITextMeasurer measurer) =>
        _measurer = measurer ?? throw new ArgumentNullException(nameof(measurer));

    /// <summary>
    /// Lays <paramref name="runs"/> out into the lines of the box described by
    /// <paramref name="options"/>.
    /// </summary>
    /// <param name="runs">The paragraph's runs, in reading order.</param>
    /// <param name="options">The box, alignment, line-spacing rule and tab stops.</param>
    /// <returns>
    /// The lines, in order. A paragraph with no text yields one empty line, because an
    /// empty paragraph still occupies a line on the page.
    /// </returns>
    /// <exception cref="ArgumentNullException">
    /// <paramref name="runs"/> or <paramref name="options"/> is null.
    /// </exception>
    public IReadOnlyList<LaidLine> LayOut(IReadOnlyList<ResolvedRun> runs, TextLayoutOptions options)
    {
        ArgumentNullException.ThrowIfNull(runs);
        ArgumentNullException.ThrowIfNull(options);

        var characters = Flatten(runs);
        var stops = options.TabStops.OrderBy(stop => stop.Position).ToArray();

        // A memo of every advance the seam is asked for this layout: (font, text) ->
        // the shaped advance. The line loop measures prefix advances through it, so a
        // fragment's advance telescopes to the shaped width of its whole text — the
        // width the renderer draws it at — and a prefix measured once is not measured
        // again.
        var advances = new Dictionary<(FontSpec, string), double>();

        double Advance(FontSpec font, string text)
        {
            if (text.Length == 0)
                return 0;

            if (!advances.TryGetValue((font, text), out double width))
            {
                width = _measurer.MeasureWidth(font, text);
                advances.Add((font, text), width);
            }

            return width;
        }

        // The advance of the text from `start` up to the next space, tab or line
        // break, shaped the way the renderer will draw it: consecutive same-face
        // characters are one shaping group, and the first group continues the open
        // fragment's context when the caller passes one — a face change inside the
        // word starts a fragment of its own, which shapes standalone.
        double SpanWidth(int start, string? context, FontSpec contextFont)
        {
            double total = 0;
            int i = start;

            while (i < characters.Count && !IsBreakCharacter(characters[i].Value))
            {
                var groupFont = characters[i].Font;
                int end = i;
                while (end < characters.Count && !IsBreakCharacter(characters[end].Value) &&
                       characters[end].Font.Equals(groupFont))
                    end++;

                var group = new string(characters.GetRange(i, end - i).ConvertAll(c => c.Value).ToArray());
                total += context is not null && contextFont.Equals(groupFont)
                    ? Advance(groupFont, context + group) - Advance(contextFont, context)
                    : Advance(groupFont, group);

                context = null; // only the first group continues the context
                i = end;
            }

            return total;
        }

        double baseWidth = options.Width - options.LeftIndent - options.RightIndent;
        double firstLineIndent = options.FirstLineIndent ?? 0;

        var lines = new List<LaidLine>();
        int index = 0;

        // A manual line break ends the line where it stands; when the break was the
        // last character the paragraph mark still lands on a line of its own — the
        // way Word shows it — so one more, empty, line follows the break.
        bool markLine = false;

        while (index < characters.Count || markLine)
        {
            markLine = false;
            bool isFirstLine = lines.Count == 0;
            double indent = isFirstLine ? firstLineIndent : 0;
            double available = baseWidth - indent;
            double origin = options.LeftIndent + indent;

            var fragments = new List<TextFragment>();

            // The face of the break that ends this line, when a break ends it: Word gives
            // the break's run a line box of its own on the line it stands on, and the line
            // stands at the tallest face on it — the break's included.
            FontSpec? breakFont = null;

            // The line's running advance and the fragment being accumulated into it. A
            // fragment ends at a font change, a tab or a line break — a fragment carries
            // one font, so a run that changes face underneath it starts a new one.
            double advance = 0;
            bool firstOnLine = true;
            bool fragmentOpen = false;
            var text = new StringBuilder();
            FontSpec font = default;
            double baseline = 0;
            double fragmentX = 0;
            RunDecorations decorations = RunDecorations.None;

            void Flush()
            {
                if (!fragmentOpen)
                    return;

                fragments.Add(new TextFragment(text.ToString(), fragmentX, baseline, font)
                {
                    Decorations = decorations,
                });
                text.Clear();
                fragmentOpen = false;
            }

            void Emit(Ch character, double at)
            {
                // A fragment ends where the font *or* the painting changes — two runs
                // in the same face but different colours are two fragments, because the
                // renderer paints each with its own ink.
                if (!fragmentOpen || !font.Equals(character.Font) ||
                    !decorations.Equals(character.Decorations))
                {
                    Flush();
                    fragmentOpen = true;
                    font = character.Font;
                    fragmentX = at;
                    baseline = character.Baseline;
                    decorations = character.Decorations;
                }

                text.Append(character.Value);
            }

            while (index < characters.Count)
            {
                var character = characters[index];

                if (character.Value == '\n')
                {
                    // A manual line break (w:br) — Word's shift+Enter. The fragment
                    // ends here and the next line starts fresh; the character itself
                    // is consumed, and the line it ends is the line below. The break's
                    // own face joins the line's metrics: a leading break stands its
                    // blank line at the break's face, the way Word shows it.
                    breakFont = character.Font;
                    Flush();
                    index++;
                    markLine = true;
                    break;
                }

                if (character.Value == '\t')
                {
                    Flush();

                    // A right- or centre-aligned stop places the text that follows it, so
                    // the stop needs that text's width before its position is known. The
                    // stop is an absolute position in the text column while the advance
                    // counts from the line's origin — a hanging first line starts left
                    // of the margin, and the stop must not move with it.
                    double following = SpanWidth(index + 1, null, default);
                    var stop = FirstStop(stops, origin + advance);
                    double target = stop.Alignment switch
                    {
                        WordTabAlignment.Right => stop.Position - following,
                        WordTabAlignment.Center => stop.Position - following / 2,
                        _ => stop.Position,
                    };

                    advance = Math.Max(0, target - origin);
                    index++;
                    firstOnLine = false;

                    // A stop past the right margin pushes the line over: Word ends it.
                    if (available >= 0 && advance > available)
                        break;

                    continue;
                }

                if (character.Value == ' ')
                {
                    // A space is kept only when the word after it stays on this line;
                    // otherwise it is the break, and it is dropped. A line never begins
                    // with one, or every wrapped line after the first would start late.
                    int next = index;
                    while (next < characters.Count && characters[next].Value == ' ')
                        next++;

                    if (firstOnLine)
                    {
                        index = next;
                        continue;
                    }

                    // The run's advance, shaped in the context the renderer will draw
                    // it in: the run continues the open fragment when its face matches,
                    // and a run that opens a fragment of its own shapes standalone.
                    var spaceFont = characters[index].Font;
                    var spaces = new string(' ', next - index);
                    double spaceWidth = fragmentOpen && font.Equals(spaceFont)
                        ? Advance(spaceFont, text.ToString() + spaces) - Advance(spaceFont, text.ToString())
                        : Advance(spaceFont, spaces);

                    // The word after the run, shaped the same way: its first group
                    // continues the space run's fragment when the face matches, and a
                    // face change inside the word shapes standalone — the way the
                    // renderer's fragments will draw it.
                    string wordContext = fragmentOpen && font.Equals(spaceFont)
                        ? text.ToString() + spaces
                        : spaces;
                    double wordWidth = next < characters.Count
                        ? SpanWidth(next, wordContext, spaceFont)
                        : 0;

                    // A space run at the paragraph's end ends the paragraph, not a line:
                    // Word drops the trailing space with the wrap and stands no mark line
                    // after it. The index moves past the spaces so the outer loop ends
                    // here instead of opening a blank line for the dropped spaces.
                    if (next >= characters.Count)
                    {
                        index = next;
                        break;
                    }

                    if (advance + spaceWidth + wordWidth > available)
                        break;

                    Emit(character, advance);
                    advance += spaceWidth;
                    index = next;
                    firstOnLine = false;
                    continue;
                }

                // The character's advance, shaped in the context the renderer will
                // draw it in: the marginal prefix advance of the open fragment's
                // text — the prefix advances telescope to the fragment's shaped
                // width, exactly what the renderer draws — or the standalone single
                // character when the character opens a fragment of its own.
                double characterWidth = fragmentOpen && font.Equals(character.Font)
                    ? Advance(font, text.ToString() + character.Value) - Advance(font, text.ToString())
                    : Advance(character.Font, character.Value.ToString());

                if (!firstOnLine && advance + characterWidth > available)
                    break;

                Emit(character, advance);
                advance += characterWidth;
                firstOnLine = false;
                index++;
            }

            Flush();

            lines.Add(BuildLine(fragments, advance, options, origin, breakFont));
        }

        if (lines.Count == 0)
        {
            // An empty paragraph still occupies a line: the paragraph mark's face at
            // the paragraph's spacing rule, the way Word shows it.
            var (height, baseline) = LineMetrics([], options);
            lines.Add(new LaidLine { Height = height, Baseline = baseline, Fragments = [] });
        }

        return lines;
    }

    /// <summary>
    /// Turns a finished line's fragments and advance into the laid-out line, applying the
    /// paragraph's alignment and line-spacing rule.
    /// </summary>
    private LaidLine BuildLine(
        List<TextFragment> fragments, double advance, TextLayoutOptions options, double origin,
        FontSpec? breakFont = null)
    {
        double available = options.Width - options.LeftIndent - options.RightIndent;
        double offset = options.Alignment switch
        {
            WordAlignment.Center => Math.Max(0, (available - advance) / 2),
            WordAlignment.Right => Math.Max(0, available - advance),
            // Justify needs inter-word spacing distribution; the plan records it as
            // deferred, and laying it out as left is what "deferred" means here.
            _ => 0,
        };

        var positioned = fragments
            .Select(fragment => fragment with { X = origin + offset + fragment.X })
            .ToArray();

        var (height, baseline) = LineMetrics(positioned, options, breakFont);

        return new LaidLine
        {
            Height = height,
            Baseline = baseline,
            Fragments = positioned,
        };
    }

    /// <summary>
    /// The line's height and baseline: the tallest face on the line decides both — its
    /// full line height (ascent, descent and the line gap Word's single spacing
    /// carries) is the natural height, its ascent is where the baseline sits. The
    /// paragraph's line-spacing rule then scales, pins or floors the height; the
    /// baseline stays where the natural line put it, and the space a rule adds falls
    /// below the text.
    /// </summary>
    private (double Height, double Baseline) LineMetrics(
        IReadOnlyList<TextFragment> fragments, TextLayoutOptions options,
        FontSpec? breakFont = null)
    {
        double natural = 0;
        double baseline = 0;

        foreach (var fragment in fragments)
        {
            double height = _measurer.MeasureLineHeight(fragment.Font);

            if (height > natural)
            {
                natural = height;
                baseline = _measurer.MeasureAscent(fragment.Font);
            }
        }

        // The break's run has a line box on the line it stands on even when it paints
        // nothing: a leading break's blank line stands at the break's own face — the
        // tall face of the CV's break runs included — not at the mark's.
        if (breakFont is { } br)
        {
            double height = _measurer.MeasureLineHeight(br);

            if (height > natural)
            {
                natural = height;
                baseline = _measurer.MeasureAscent(br);
            }
        }

        // A line with no ink — an empty paragraph, or one whose only content is a
        // manual break — still stands at one line of the paragraph mark's face, under
        // the paragraph's spacing rule like any other line.
        if (natural == 0 && options.EmptyLineFont is { } mark)
        {
            natural = _measurer.MeasureLineHeight(mark);
            baseline = _measurer.MeasureAscent(mark);
        }

        if (options.LineSpacing is not double value)
            return (natural, baseline);

        double ruled = options.LineSpacingRule switch
        {
            WordLineSpacingRule.Exactly => value,
            WordLineSpacingRule.AtLeast => Math.Max(natural, value),
            WordLineSpacingRule.Single => natural,
            // Multiple, and the bare-value reading D3.2 shipped: a height multiplier.
            _ => natural * value,
        };

        return (ruled, baseline);
    }

    /// <summary>
    /// Whether a character ends a shaping group: a space, a tab or a line break — the
    /// word boundaries the wrap rule and the shaper both break at.
    /// </summary>
    private static bool IsBreakCharacter(char value) =>
        value is ' ' or '\t' or '\n';

    /// <summary>
    /// The first stop after <paramref name="advance"/>: the paragraph's own when it has
    /// one left, otherwise the next position on Word's default grid.
    /// </summary>
    private static WordTabStop FirstStop(WordTabStop[] stops, double advance)
    {
        foreach (var stop in stops)
        {
            if (stop.Position > advance + 1e-9)
                return stop;
        }

        double interval = DefaultTabIntervalPt;
        return new WordTabStop((Math.Floor(advance / interval) + 1) * interval, WordTabAlignment.Left);
    }

    /// <summary>
    /// The paragraph's runs as a flat character stream, each character carrying the font
    /// it is set in — with a super/subscript run's size already scaled, because the
    /// scaling changes the advance and therefore where the line breaks.
    /// </summary>
    private static List<Ch> Flatten(IReadOnlyList<ResolvedRun> runs)
    {
        var characters = new List<Ch>();
        foreach (var run in runs)
        {
            if (string.IsNullOrEmpty(run.Text))
                continue;

            var font = Scale(run);
            // The raise is a fraction of the *parent's* em, not the scaled one: Word
            // lifts superscript text relative to the size it was set at.
            double baseline = BaselineShift(run, run.Font.SizePt);
            foreach (var value in run.Text)
                characters.Add(new Ch(value, font) { Baseline = baseline, Decorations = run.Decorations });
        }

        return characters;
    }

    /// <summary>A super/subscript run's font, at the scaled size; a normal run's own.</summary>
    private static FontSpec Scale(ResolvedRun run) =>
        run.VerticalText is WordVerticalTextAlignment.Normal or null
            ? run.Font
            : run.Font.WithSize(run.Font.SizePt * ScriptScale);

    /// <summary>
    /// How far a super/subscript run's baseline sits from the line's, in points: negative
    /// raises it, positive lowers it. Normal text sits on the baseline.
    /// </summary>
    private static double BaselineShift(ResolvedRun run, double parentSizePt) =>
        run.VerticalText switch
        {
            WordVerticalTextAlignment.Superscript => -parentSizePt * SuperscriptEm,
            WordVerticalTextAlignment.Subscript => parentSizePt * SubscriptEm,
            _ => 0,
        };

    /// <summary>One character of a paragraph, with the font it is set in.</summary>
    /// <param name="Value">The character.</param>
    /// <param name="Font">The font the character is set in.</param>
    private readonly record struct Ch(char Value, FontSpec Font)
    {
        /// <summary>The baseline's offset from the line's, in points.</summary>
        public double Baseline { get; init; }

        /// <summary>The resolved decorations the character is painted with.</summary>
        public RunDecorations Decorations { get; init; }
    }
}