namespace FluentDocx.Model;

/// <summary>
/// How a table is aligned on the page (<c>w:jc</c> in the table's properties).
/// A table is aligned, not justified — the set is what OOXML and python-docx's
/// <c>WD_TABLE_ALIGNMENT</c> both offer.
/// </summary>
public enum WordTableAlignment
{
    /// <summary>Aligned to the left margin (the default).</summary>
    Left,

    /// <summary>Centred on the page.</summary>
    Center,

    /// <summary>Aligned to the right margin.</summary>
    Right,
}