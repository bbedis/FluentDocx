namespace FluentDocx.Model;

/// <summary>
/// The underline style, as OOXML's <c>w:u</c> enumeration names them. The set is
/// the format's own — an underline is one of these named styles, not a bool — so
/// the model names exactly what the serializer can express.
/// </summary>
/// <remarks>
/// <see cref="WordRun.Underline"/> (a plain bool) stays the common case: it means
/// <see cref="Single"/>. This enum refines it for the styles a caller who needs
/// more than a single line asks for. <see cref="None"/> clears the line.
/// </remarks>
public enum WordUnderline
{
    /// <summary>No line — clears an underline inherited from a style.</summary>
    None,

    /// <summary>A single line (the default when <see cref="WordRun.Underline"/> is true).</summary>
    Single,

    /// <summary>A line under words only, not spaces.</summary>
    Words,

    /// <summary>A double line.</summary>
    Double,

    /// <summary>A dotted line.</summary>
    Dotted,

    /// <summary>A dotted line, heavier.</summary>
    DottedHeavy,

    /// <summary>A dashed line, heavier.</summary>
    DashedHeavy,

    /// <summary>A long-dashed line.</summary>
    DashLong,

    /// <summary>A long-dashed line, heavier.</summary>
    DashLongHeavy,

    /// <summary>A wavy line.</summary>
    Wave,

    /// <summary>A wavy line, heavier.</summary>
    WavyHeavy,

    /// <summary>A wavy line, double.</summary>
    WavyDouble,

    /// <summary>A thick line.</summary>
    Thick,

    /// <summary>A dashed line.</summary>
    Dash,

    /// <summary>A dot–dash line.</summary>
    DotDash,

    /// <summary>A dot–dot–dash line.</summary>
    DotDotDash,

    /// <summary>A dash–dot line, heavier.</summary>
    DashDotHeavy,

    /// <summary>A dash–dot–dot line, heavier.</summary>
    DashDotDotHeavy,
}