namespace FluentDocx.Model;

/// <summary>
/// A row in a <see cref="WordTable"/>. Rows may be ragged (different cell
/// counts); normalization to the table's column count happens at serialization.
/// </summary>
public sealed class WordRow
{
    /// <summary>The cells in this row, in order.</summary>
    public IReadOnlyList<WordCell> Cells { get; }

    internal WordRow(IEnumerable<WordCell> cells)
    {
        Cells = cells.ToList();
    }
}
