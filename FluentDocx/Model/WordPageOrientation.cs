namespace FluentDocx.Model;

/// <summary>Page orientation for a section. Used by both serializers.</summary>
/// <remarks>Wire up via `WordDocument.Orientation(orientation)` in v4.</remarks>
public enum WordPageOrientation
{
    /// <summary>Portrait (default).</summary>
    Portrait = 0,

    /// <summary>Landscape (wider than tall).</summary>
    Landscape = 1
}
