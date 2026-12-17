using System.Text;
using FluentDocx.Model;

namespace FluentDocx.Operations;

/// <summary>
/// The half of HTML and Markdown import (FR-25) that is not about either format: the
/// URL allowlist both conversion directions share, and the reading of a
/// <c>style</c> attribute. Internal — no parser type reaches a public signature, so
/// NFR-3's clean boundary holds without a seam.
/// </summary>
/// <remarks>
/// The allowlist lives here rather than in <see cref="HtmlConverter"/> because both
/// directions need the same answer: an href that runs script in a browser is not a
/// link on the way out and not a link on the way in. One function, so the two cannot
/// drift.
/// </remarks>
internal static class ImportMapping
{
    /// <summary>
    /// True when the URL's scheme cannot run script in a browser: <c>http</c>,
    /// <c>https</c>, <c>mailto</c>, or no scheme at all (a relative URL). Anything
    /// else — <c>javascript:</c>, <c>data:</c>, <c>vbscript:</c> — is not carried.
    /// </summary>
    /// <param name="url">The URL to classify; <see langword="null"/> or empty counts as safe.</param>
    public static bool IsSafeScheme(string? url)
    {
        if (string.IsNullOrEmpty(url))
        {
            return true;
        }

        var colon = url!.IndexOf(':');
        if (colon < 0)
        {
            return true;
        }

        var scheme = url[..colon];
        // A colon after a path separator belongs to the path, not the scheme
        // ("C:/docs/a:b.html" is a path, not a scheme named "C").
        if (scheme.IndexOfAny(new[] { '/', '?', '#' }) >= 0)
        {
            return true;
        }

        return scheme.Equals("http", StringComparison.OrdinalIgnoreCase)
            || scheme.Equals("https", StringComparison.OrdinalIgnoreCase)
            || scheme.Equals("mailto", StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Whether a path's extension names markup this library imports as HTML (FR-25). The
    /// extension list lives here so the routing call sites cannot disagree about it.
    /// </summary>
    /// <param name="path">The path whose extension is read.</param>
    public static bool IsMarkupPath(string path) =>
        Path.GetExtension(path).ToLowerInvariant() is ".html" or ".htm";

    /// <summary>
    /// Whether a path's extension names Markdown (FR-25) — the other markup this library
    /// imports, and the one <c>Load</c> must not hand to the HTML importer.
    /// </summary>
    /// <param name="path">The path whose extension is read.</param>
    public static bool IsMarkdownPath(string path) =>
        Path.GetExtension(path).ToLowerInvariant() is ".md" or ".markdown";

    /// <summary>
    /// Reads the bytes an image reference names, or says why it could not. Importing markup
    /// is accepting untrusted input, so the two routes out of it are closed off: a
    /// <c>data:</c> URI decodes to bytes, and a scheme-less relative <c>src</c> resolves
    /// against the input's own folder. An absolute path, a <c>file:</c> URL, a path
    /// normalising outside that folder and every network scheme are refused — an import
    /// performs no fetch and reads nothing the caller did not hand it.
    /// </summary>
    /// <param name="src">The <c>src</c> or destination the markup states.</param>
    /// <param name="baseFolder">
    /// The folder a relative reference resolves against, or <see langword="null"/> when the
    /// markup came from a stream or from text and names no folder.
    /// </param>
    /// <param name="data">The bytes, when they could be read.</param>
    /// <param name="refusal">Why they could not be, for the record.</param>
    /// <returns><see langword="true"/> when bytes were read.</returns>
    public static bool TryReadImageData(string? src, string? baseFolder, out byte[] data, out string refusal)
    {
        data = [];
        refusal = string.Empty;

        if (string.IsNullOrWhiteSpace(src))
        {
            refusal = "the src states nothing";
            return false;
        }

        // Trimmed once, here: IsBesideTheInput classifies the trimmed text and the path
        // below is built from this one, so the two cannot disagree about the same src.
        src = src.Trim();

        if (src.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
        {
            var comma = src.IndexOf(',');
            if (comma < 0)
            {
                refusal = "a data: URI with no payload";
                return false;
            }

            try
            {
                // The header before the comma says whether the payload is base64 or
                // percent-encoded; a data: URI with neither is read as base64, which is
                // what a browser does with one it cannot parse.
                data = src[..comma].Contains(";base64", StringComparison.OrdinalIgnoreCase)
                    ? Convert.FromBase64String(src[(comma + 1)..])
                    : Encoding.UTF8.GetBytes(Uri.UnescapeDataString(src[(comma + 1)..]));
            }
            catch (FormatException)
            {
                refusal = "a data: URI whose payload does not decode";
                return false;
            }

            if (data.Length == 0)
            {
                refusal = "a data: URI with an empty payload";
                return false;
            }

            return true;
        }

        if (!IsBesideTheInput(src))
        {
            refusal = "the src names a URL or an absolute path, and an import fetches nothing";
            return false;
        }

        if (baseFolder is null)
        {
            refusal = "a relative src with no folder to resolve it against";
            return false;
        }

        string full;
        try
        {
            var baseFull = Path.GetFullPath(baseFolder);
            // A folder that already is a root ends in its separator, so appending one would
            // make a prefix no path beneath it can start with — "/" plus "/" is "//".
            var prefix = baseFull.EndsWith(Path.DirectorySeparatorChar)
                ? baseFull
                : baseFull + Path.DirectorySeparatorChar;

            full = Path.GetFullPath(Path.Combine(baseFull, src));
            if (!full.StartsWith(prefix, StringComparison.Ordinal))
            {
                refusal = "a src that normalises outside the input's folder";
                return false;
            }
        }
        catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException)
        {
            refusal = "a src that is not a path";
            return false;
        }

        if (!File.Exists(full))
        {
            refusal = "a src that names no file";
            return false;
        }

        data = File.ReadAllBytes(full);
        return true;
    }

    /// <summary>
    /// True when the reference names a file <em>beside the input</em> rather than a URL: no
    /// scheme, no root, no drive letter. Everything else — an absolute path, a <c>file:</c>
    /// URL, <c>https://</c>, a rooted path — is refused, because an import reads nothing
    /// outside the folder its own input came from and fetches nothing at all.
    /// </summary>
    /// <param name="url">The <c>src</c> or <c>href</c> to classify.</param>
    public static bool IsBesideTheInput(string? url)
    {
        if (string.IsNullOrWhiteSpace(url))
        {
            return false;
        }

        var text = url!.Trim();
        if (text.StartsWith('/') || text.StartsWith('\\'))
        {
            return false;
        }

        var colon = text.IndexOf(':');
        if (colon < 0)
        {
            return true;
        }

        // A separator before the first colon means that colon belongs to the path, not to
        // a scheme — "images/2026:q4.png" is a file beside the input.
        var separator = text.IndexOfAny(['/', '?', '#']);
        return separator >= 0 && separator < colon;
    }

    /// <summary>
    /// The value of one declaration in a <c>style</c> attribute, trimmed and lowercased,
    /// or <see langword="null"/> when the attribute states no such property. Splitting on
    /// <c>;</c> then <c>:</c> is all the reading a style attribute gets: a value that does
    /// not parse is ignored, never guessed.
    /// </summary>
    /// <param name="style">The attribute's value; <see langword="null"/> states nothing.</param>
    /// <param name="property">The CSS property name to look for.</param>
    public static string? CssValue(string? style, string property)
    {
        if (string.IsNullOrEmpty(style))
        {
            return null;
        }

        foreach (var declaration in style!.Split(';'))
        {
            var colon = declaration.IndexOf(':');
            if (colon < 0)
            {
                continue;
            }

            if (declaration[..colon].Trim().Equals(property, StringComparison.OrdinalIgnoreCase))
            {
                return declaration[(colon + 1)..].Trim().ToLowerInvariant();
            }
        }

        return null;
    }

    /// <summary>
    /// Whether a <c>style</c> attribute states <c>page-break-before: always</c> — how
    /// <see cref="HtmlConverter"/> writes a section break.
    /// </summary>
    /// <param name="style">The attribute's value; <see langword="null"/> states nothing.</param>
    public static bool StatesPageBreakBefore(string? style) =>
        CssValue(style, "page-break-before") == "always";

    /// <summary>
    /// Reads a CSS colour. Three- and six-digit hex are the two spellings this import
    /// accepts — <c>#abc</c> expands to <c>#aabbcc</c> — and anything else, named colours
    /// and <c>rgb()</c> included, states nothing rather than being guessed.
    /// </summary>
    /// <param name="text">The attribute's value.</param>
    /// <param name="color">The colour, when one could be read.</param>
    /// <returns><see langword="true"/> when a colour was read.</returns>
    public static bool TryColor(string? text, out WordColor? color)
    {
        color = null;
        if (string.IsNullOrWhiteSpace(text))
        {
            return false;
        }

        var hex = text!.Trim();
        if (hex.StartsWith('#'))
        {
            hex = hex[1..];
        }

        if (hex.Length == 3)
        {
            hex = $"{hex[0]}{hex[0]}{hex[1]}{hex[1]}{hex[2]}{hex[2]}";
        }

        if (hex.Length != 6)
        {
            return false;
        }

        try
        {
            color = WordColor.FromHex(hex);
            return true;
        }
        catch (FormatException)
        {
            // Not hex after all — "zzzzzz" reads as nothing rather than throwing.
            return false;
        }
    }

    /// <summary>Reads a CSS <c>text-align</c> value.</summary>
    /// <param name="value">The declaration's value.</param>
    /// <param name="alignment">The alignment, when the value names one.</param>
    /// <returns><see langword="true"/> when an alignment was read.</returns>
    public static bool TryAlignment(string? value, out WordAlignment? alignment)
    {
        alignment = value?.ToLowerInvariant() switch
        {
            "left" => WordAlignment.Left,
            "center" => WordAlignment.Center,
            "right" => WordAlignment.Right,
            "justify" => WordAlignment.Justify,
            _ => null,
        };
        return alignment is not null;
    }

    /// <summary>
    /// Reads a highlight colour named the way <see cref="HtmlConverter"/> writes one
    /// (<c>&lt;mark data-highlight="Yellow"&gt;</c>). The set is OOXML's own enumeration,
    /// so a name outside it states nothing.
    /// </summary>
    /// <param name="name">The attribute's value.</param>
    /// <param name="highlight">The highlight, when the name names one.</param>
    /// <returns><see langword="true"/> when a highlight was read.</returns>
    public static bool TryHighlight(string? name, out WordHighlight? highlight)
    {
        highlight = null;
        if (string.IsNullOrWhiteSpace(name))
        {
            return false;
        }

        // Enum.TryParse would also read "1" as a member's number and "Black,White" as a
        // combination of two, neither of which a highlight is — so the name has to be one
        // the enumeration actually spells.
        var spelling = name.Trim();
        if (!Enum.GetNames<WordHighlight>().Contains(spelling, StringComparer.OrdinalIgnoreCase))
        {
            return false;
        }

        highlight = Enum.Parse<WordHighlight>(spelling, ignoreCase: true);
        return true;
    }

    /// <summary>
    /// The formatting one inline node has carried down to the text it wraps. A value, so a
    /// nested <c>&lt;strong&gt;</c> ends with its own tag and does not bold what follows —
    /// both importers read it the same way, because both are answering the same question.
    /// </summary>
    public readonly record struct RunState
    {
        public bool? Bold { get; init; }
        public bool? Italic { get; init; }
        public bool? Underline { get; init; }
        public bool? Strike { get; init; }
        public string? FontName { get; init; }
        public WordColor? Color { get; init; }
        public WordHighlight? Highlight { get; init; }
        public WordVerticalTextAlignment? VerticalText { get; init; }
        public string? HyperlinkUrl { get; init; }
    }

    /// <summary>
    /// The runs one block has accumulated. Text is never merged into a previous run: one
    /// run per span out is one span per run back, which is what makes the round trip exact.
    /// </summary>
    public sealed class InlineBuffer
    {
        private readonly List<WordRun> _runs = [];

        public List<WordRun> Runs => _runs;

        /// <summary>
        /// Appends a run already built, keeping the formatting it states. Merging one block's
        /// runs into another's through <see cref="Add"/> would restate every property the run
        /// carries, and a property left out of the restatement is a property lost.
        /// </summary>
        public void AddRun(WordRun run) => _runs.Add(run);

        public void Add(string value, RunState state)
        {
            if (value.Length == 0)
            {
                return;
            }

            _runs.Add(new WordRun(value)
            {
                Bold = state.Bold,
                Italic = state.Italic,
                Underline = state.Underline,
                Strike = state.Strike,
                FontName = state.FontName,
                Color = state.Color,
                Highlight = state.Highlight,
                VerticalText = state.VerticalText,
                HyperlinkUrl = state.HyperlinkUrl,
            });
        }
    }
}