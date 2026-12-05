using System.Text;

namespace FluentDocx.Internal;

/// <summary>
/// String manipulation utilities.
/// </summary>
internal static class StringHelper
{
    /// <summary>
    /// Escapes XML special characters (&lt; &gt; &amp; &quot; &apos;).
    /// </summary>
    public static string EscapeXml(string value)
    {
        if (string.IsNullOrEmpty(value))
            return string.Empty;

        var sb = new StringBuilder(value.Length);
        foreach (var c in value)
        {
            sb.Append(c switch
            {
                '&' => "&amp;",
                '<' => "&lt;",
                '>' => "&gt;",
                '"' => "&quot;",
                '\'' => "&apos;",
                _ => c.ToString(),
            });
        }
        return sb.ToString();
    }

    /// <summary>
    /// Unescapes XML entities.
    /// </summary>
    public static string UnescapeXml(string value)
    {
        if (string.IsNullOrEmpty(value))
            return string.Empty;

        return value
            .Replace("&amp;", "&")
            .Replace("&lt;", "<")
            .Replace("&gt;", ">")
            .Replace("&quot;", "\"")
            .Replace("&apos;", "'");
    }

    /// <summary>
    /// Checks if a string is null or whitespace.
    /// </summary>
    public static bool IsNullOrWhiteSpace(string? value) => string.IsNullOrWhiteSpace(value);

    /// <summary>
    /// Checks if a string is null or empty.
    /// </summary>
    public static bool IsNullOrEmpty(string? value) => string.IsNullOrEmpty(value);

    /// <summary>
    /// Replaces all occurrences of a token pattern (e.g., "{{key}}") in text.
    /// </summary>
    public static string ReplaceToken(string text, string token, string? replacement)
    {
        if (string.IsNullOrEmpty(text))
            return text ?? string.Empty;
        return text.Replace(token, replacement ?? string.Empty);
    }

    /// <summary>
    /// Joins strings with a separator, skipping null/empty values.
    /// </summary>
    public static string JoinNonEmpty(string separator, params string?[] values)
    {
        var nonEmpty = values.Where(v => !string.IsNullOrEmpty(v));
        return string.Join(separator, nonEmpty);
    }

    /// <summary>
    /// Truncates a string to a maximum length, appending "..." if truncated.
    /// </summary>
    public static string Truncate(string? value, int maxLength)
    {
        if (string.IsNullOrEmpty(value))
            return value ?? string.Empty;
        if (value.Length <= maxLength)
            return value;
        return value.Substring(0, maxLength) + "...";
    }
}
