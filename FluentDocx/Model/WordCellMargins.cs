namespace FluentDocx.Model;

/// <summary>
/// The padding between a table's cell borders and its content, per side, in
/// points — the model's unit convention (<see cref="WordParagraph.FontSize"/>
/// and friends are points too). Emitted as <c>w:tblCellMar</c>.
/// </summary>
/// <remarks>
/// A side left <see langword="null"/> is not written, so the table style or
/// Word's own default answers for it — "unset" is not "zero".
/// </remarks>
public sealed class WordCellMargins
{
    /// <summary>Space above the cell content, in points.</summary>
    public double? Top { get; set; }

    /// <summary>Space below the cell content, in points.</summary>
    public double? Bottom { get; set; }

    /// <summary>Space left of the cell content, in points.</summary>
    public double? Left { get; set; }

    /// <summary>Space right of the cell content, in points.</summary>
    public double? Right { get; set; }
}