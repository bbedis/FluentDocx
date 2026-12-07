namespace FluentDocx.Model;

/// <summary>
/// How text aligns against a tab stop (<c>w:tab</c>'s <c>w:val</c>). The set is
/// what OOXML names for a stop other than <c>clear</c> — a stop either places
/// text or removes a previous stop, and this enum is the placing half.
/// </summary>
public enum WordTabAlignment
{
    /// <summary>Text starts at the stop.</summary>
    Left,

    /// <summary>Text is centred on the stop.</summary>
    Center,

    /// <summary>Text ends at the stop — what a right-aligned date against a stop asks for.</summary>
    Right,

    /// <summary>Text aligns on a decimal point at the stop.</summary>
    Decimal,

    /// <summary>A vertical bar is drawn at the stop.</summary>
    Bar,
}