namespace FluentDocx.Model;

/// <summary>
/// The filler character a tab stop draws between the text and the stop
/// (<c>w:tab</c>'s <c>w:leader</c>). The set is OOXML's own — a leader is one
/// of these named characters, not an arbitrary glyph.
/// </summary>
public enum WordTabLeader
{
    /// <summary>No filler — spaces only (the default).</summary>
    None,

    /// <summary>A dot leader.</summary>
    Dot,

    /// <summary>A heavy dot leader.</summary>
    Heavy,

    /// <summary>A hyphen leader.</summary>
    Hyphen,

    /// <summary>A middle dot leader.</summary>
    MiddleDot,

    /// <summary>An underscore leader.</summary>
    Underscore,
}