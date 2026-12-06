namespace FluentDocx.Model;

/// <summary>
/// Fluent builder for multi-run paragraphs. Each call to <see cref="Text(string)"/>
/// captures the current formatting state and starts a new run with that formatting.
/// Formatting setters configure the state *before* the next Text() call.
/// </summary>
public sealed class WordRunBuilder
{
    private bool? _bold;
    private bool? _italic;
    private double? _fontSize;
    private string? _fontName;
    private WordColor? _color;
    private string? _hyperlinkUrl;

    internal List<WordRun> Runs { get; } = new();

    /// <summary>Starts (or continues) a run with the given text and current formatting.</summary>
    public WordRunBuilder Text(string text)
    {
        if (text is null) text = string.Empty;

        // Before committing this run, apply hyperlink from prior builder call.
        var run = new WordRun(text)
        {
            Bold = _bold,
            Italic = _italic,
            FontSize = _fontSize,
            FontName = _fontName,
            Color = _color,
            HyperlinkUrl = _hyperlinkUrl,
        };
        Runs.Add(run);

        // Reset per-run state for the next Text() call.
        _bold = null;
        _italic = null;
        _fontSize = null;
        _fontName = null;
        _color = null;
        _hyperlinkUrl = null;
        return this;
    }

    public WordRunBuilder Bold()  { _bold = true;   return this; }
    public WordRunBuilder Italic() { _italic = true; return this; }

    /// <summary>Sets the font size in points for the next <see cref="Text"/> call.</summary>
    public WordRunBuilder FontSize(double pts) { _fontSize = pts; return this; }

    /// <summary>Sets the font family name for the next <see cref="Text"/> call.</summary>
    public WordRunBuilder FontName(string name) { _fontName = name ?? string.Empty; return this; }

    /// <summary>Sets the foreground colour for the next <see cref="Text"/> call.</summary>
    public WordRunBuilder Color(WordColor color) { _color = color; return this; }

    /// <summary>Makes the next <see cref="Text"/> call a hyperlink to <paramref name="url"/>.</summary>
    public WordRunBuilder Hyperlink(string url)
    {
        ArgumentNullException.ThrowIfNull(url);
        _hyperlinkUrl = url;
        return this;
    }

    /// <summary>Built the runs into a new <see cref="WordParagraph"/> with the given configuration.</summary>
    internal WordParagraph BuildInto(WordParagraph target)
    {
        // Flush any pending formatting state (set after last Text()) into the last run with content.
        if (Runs.Count > 0 && (_bold.HasValue || _italic.HasValue || _fontSize.HasValue || _fontName != null || _color != null || _hyperlinkUrl != null))
        {
            // Find the last run with non-empty text to attach pending state.
            var lastContentRun = Runs.Where(r => !string.IsNullOrEmpty(r.Text)).LastOrDefault();
            if (lastContentRun is not null)
            {
                if (_bold.HasValue)   lastContentRun.Bold   = _bold;
                if (_italic.HasValue) lastContentRun.Italic = _italic;
                if (_fontSize.HasValue) lastContentRun.FontSize = _fontSize.Value;
                if (_fontName != null) lastContentRun.FontName = _fontName;
                if (_color != null)   lastContentRun.Color     = _color;
                if (_hyperlinkUrl != null) lastContentRun.HyperlinkUrl = _hyperlinkUrl;
            }
            else
            {
                // No content run — add a trailing empty run with the pending state.
                Runs.Add(new WordRun(string.Empty)
                {
                    Bold = _bold, Italic = _italic, FontSize = _fontSize,
                    FontName = _fontName, Color = _color, HyperlinkUrl = _hyperlinkUrl,
                });
            }
        }

        if (Runs.Count > 0)
            target.SetRuns(Runs);
        return target;
    }
}
