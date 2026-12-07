namespace FluentDocx.Model;

/// <summary>
/// Fluent builder for multi-run paragraphs. Each call to <see cref="Text(string)"/>
/// captures the current formatting state and starts a new run with that formatting.
/// Formatting setters configure the state *before* the next Text() call.
/// </summary>
/// <remarks>
/// <para>
/// The pending state is a single <see cref="WordRun"/> rather than one field per
/// property: adding a formatting property then adds one setter, not a field, a
/// copy line and a reset line in three places that had to be kept in step by hand.
/// </para>
/// </remarks>
public sealed class WordRunBuilder
{
    /// <summary>The formatting configured since the last <see cref="Text"/> call.</summary>
    private WordRun _pending = new(string.Empty);

    internal List<WordRun> Runs { get; } = new();

    /// <summary>Starts (or continues) a run with the given text and current formatting.</summary>
    public WordRunBuilder Text(string text)
    {
        if (text is null) text = string.Empty;

        // The run takes the pending formatting as it stands, then the state resets —
        // so each Text() call states what it needs and nothing more.
        var run = new WordRun(text);
        run.ApplyFormattingFrom(_pending);
        Runs.Add(run);

        _pending = new WordRun(string.Empty);
        return this;
    }

    public WordRunBuilder Bold()   { _pending.Bold = true;   return this; }
    public WordRunBuilder Italic() { _pending.Italic = true; return this; }

    /// <summary>Sets the font size in points for the next <see cref="Text"/> call.</summary>
    public WordRunBuilder FontSize(double pts) { _pending.FontSize = pts; return this; }

    /// <summary>Sets the font family name for the next <see cref="Text"/> call.</summary>
    public WordRunBuilder FontName(string name) { _pending.FontName = name ?? string.Empty; return this; }

    /// <summary>Sets the foreground colour for the next <see cref="Text"/> call.</summary>
    public WordRunBuilder Color(WordColor color) { _pending.Color = color; return this; }

    /// <summary>Makes the next <see cref="Text"/> call a hyperlink to <paramref name="url"/>.</summary>
    public WordRunBuilder Hyperlink(string url)
    {
        ArgumentNullException.ThrowIfNull(url);
        _pending.HyperlinkUrl = url;
        return this;
    }

    /// <summary>Underlines the next <see cref="Text"/> call.</summary>
    public WordRunBuilder Underline() { _pending.Underline = true; return this; }

    /// <summary>Strikes through the next <see cref="Text"/> call.</summary>
    public WordRunBuilder Strike() { _pending.Strike = true; return this; }

    /// <summary>Sets the next <see cref="Text"/> call as subscript text.</summary>
    public WordRunBuilder Subscript() { _pending.VerticalText = WordVerticalTextAlignment.Subscript; return this; }

    /// <summary>Sets the next <see cref="Text"/> call as superscript text.</summary>
    public WordRunBuilder Superscript() { _pending.VerticalText = WordVerticalTextAlignment.Superscript; return this; }

    /// <summary>Highlights the next <see cref="Text"/> call with <paramref name="color"/>.</summary>
    public WordRunBuilder Highlight(WordHighlight color) { _pending.Highlight = color; return this; }

    /// <summary>
    /// Sets the character spacing (letter tracking) in points for the next
    /// <see cref="Text"/> call.
    /// </summary>
    public WordRunBuilder CharacterSpacing(double points) { _pending.CharacterSpacing = points; return this; }

    /// <summary>Sets the underline style for the next <see cref="Text"/> call.</summary>
    public WordRunBuilder UnderlineStyle(WordUnderline style) { _pending.UnderlineStyle = style; return this; }

    /// <summary>Capitalises the next <see cref="Text"/> call.</summary>
    public WordRunBuilder AllCaps() { _pending.AllCaps = true; return this; }

    /// <summary>Sets the next <see cref="Text"/> call in small capitals.</summary>
    public WordRunBuilder SmallCaps() { _pending.SmallCaps = true; return this; }

    /// <summary>Double-strikes the next <see cref="Text"/> call.</summary>
    public WordRunBuilder DoubleStrike() { _pending.DoubleStrike = true; return this; }

    /// <summary>Embosses the next <see cref="Text"/> call.</summary>
    public WordRunBuilder Emboss() { _pending.Emboss = true; return this; }

    /// <summary>Imprints the next <see cref="Text"/> call.</summary>
    public WordRunBuilder Imprint() { _pending.Imprint = true; return this; }

    /// <summary>Hides the next <see cref="Text"/> call.</summary>
    public WordRunBuilder Hidden() { _pending.Hidden = true; return this; }

    /// <summary>Hides the next <see cref="Text"/> call on the web.</summary>
    public WordRunBuilder WebHidden() { _pending.WebHidden = true; return this; }

    /// <summary>Turns spell-check off for the next <see cref="Text"/> call.</summary>
    public WordRunBuilder NoProof() { _pending.NoProof = true; return this; }

    /// <summary>Draws the next <see cref="Text"/> call as an outline.</summary>
    public WordRunBuilder Outline() { _pending.Outline = true; return this; }

    /// <summary>Shadows the next <see cref="Text"/> call.</summary>
    public WordRunBuilder Shadow() { _pending.Shadow = true; return this; }

    /// <summary>Sets the next <see cref="Text"/> call right-to-left.</summary>
    public WordRunBuilder RightToLeft() { _pending.RightToLeft = true; return this; }

    /// <summary>Sets the next <see cref="Text"/> call as complex-script.</summary>
    public WordRunBuilder ComplexScript() { _pending.ComplexScript = true; return this; }

    /// <summary>Stops the next <see cref="Text"/> call from printing.</summary>
    public WordRunBuilder SpecVanish() { _pending.SpecVanish = true; return this; }

    /// <summary>Sets the next <see cref="Text"/> call to snap to the document grid.</summary>
    public WordRunBuilder SnapToGrid() { _pending.SnapToGrid = true; return this; }

    /// <summary>Built the runs into a new <see cref="WordParagraph"/> with the given configuration.</summary>
    internal WordParagraph BuildInto(WordParagraph target)
    {
        // Flush any pending formatting state (set after last Text()) into the last run with content.
        if (Runs.Count > 0 && _pending.HasFormatting)
        {
            // Find the last run with non-empty text to attach pending state.
            var lastContentRun = Runs.Where(r => !string.IsNullOrEmpty(r.Text)).LastOrDefault();
            if (lastContentRun is not null)
                lastContentRun.ApplyFormattingFrom(_pending);
            else
            {
                // No content run — add a trailing empty run with the pending state.
                var trailing = new WordRun(string.Empty);
                trailing.ApplyFormattingFrom(_pending);
                Runs.Add(trailing);
            }
        }

        if (Runs.Count > 0)
            target.SetRuns(Runs);
        return target;
    }
}