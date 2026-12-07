namespace FluentDocx.Model;

/// <summary>
/// Where a run's text sits relative to the line: normal, subscript or
/// superscript (<c>w:vertAlign</c>).
/// </summary>
/// <remarks>
/// This is the run's position on the line, not to be confused with
/// <see cref="WordVerticalAlignment"/>, which aligns content within a table
/// cell. The two answer different questions.
/// </remarks>
public enum WordVerticalTextAlignment
{
    /// <summary>On the baseline (the default).</summary>
    Normal,

    /// <summary>Lowered — <c>H₂O</c>.</summary>
    Subscript,

    /// <summary>Raised — x².</summary>
    Superscript,
}