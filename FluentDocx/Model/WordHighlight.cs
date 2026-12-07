namespace FluentDocx.Model;

/// <summary>
/// The text highlight colour. The set is OOXML's <c>w:highlight</c> enumeration
/// itself — a highlight is one of these named colours, not an arbitrary RGB
/// value, so the model names exactly what the format can express.
/// </summary>
public enum WordHighlight
{
    Black,
    Blue,
    Cyan,
    DarkBlue,
    DarkCyan,
    DarkGreen,
    DarkMagenta,
    DarkRed,
    DarkYellow,
    Green,
    LightGray,
    Magenta,
    Red,
    White,
    Yellow,
}