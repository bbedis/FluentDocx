using System.Text.RegularExpressions;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Redacts document text matching a regex pattern. The selector decides which text is
/// considered, and the regex pattern (compiled at construction) replaces its matches
/// with empty strings.
/// </summary>
public sealed class RegexRedactor : IDocxRedactor
{
    /// <summary>
    /// The default match timeout: a pathological pattern cannot hang the caller forever.
    /// </summary>
    public static readonly TimeSpan DefaultMatchTimeout = TimeSpan.FromSeconds(5);

    private readonly Regex _pattern;

    /// <summary>Constructs a <see cref="RegexRedactor"/> from a regex pattern string.</summary>
    /// <param name="pattern">The regex applied to each selected text.</param>
    /// <param name="matchTimeout">
    /// How long a single match may run before a <see cref="RegexMatchTimeoutException"/>
    /// is thrown. Defaults to <see cref="DefaultMatchTimeout"/>; without it a pathological
    /// pattern (like <c>(a+)+$</c>) backtracks forever on long text.
    /// </param>
    public RegexRedactor(string pattern, TimeSpan? matchTimeout = null)
    {
        ArgumentNullException.ThrowIfNull(pattern);
        _pattern = new Regex(pattern,
            RegexOptions.Compiled | RegexOptions.IgnoreCase,
            matchTimeout ?? DefaultMatchTimeout);
    }

    /// <inheritdoc />
    public void Redact(WordDocument document, Func<string, bool> selector)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(selector);

        foreach (var target in RedactionScope.Carriers(document))
        {
            if (!selector(target.Text))
                continue;

            // One pass: Replace returns an equal string when nothing matched, so a
            // zero-width match (a bare \b) does not write the text back pointlessly.
            var replaced = _pattern.Replace(target.Text, string.Empty);
            if (!string.Equals(replaced, target.Text, StringComparison.Ordinal))
                target.Set(replaced);
        }
    }
}