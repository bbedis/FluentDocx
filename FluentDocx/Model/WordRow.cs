namespace FluentDocx.Model;

/// <summary>
/// A row in a <see cref="WordTable"/>. Rows may be ragged (different cell
/// counts); normalization to the table's column count happens at serialization.
/// </summary>
public sealed class WordRow
{
    /// <summary>The cells in this row, in order.</summary>
    public IReadOnlyList<WordCell> Cells { get; }

    private readonly List<WordCell> _cells;

    internal WordRow(IEnumerable<WordCell> cells)
    {
        _cells = cells.ToList();
        Cells = _cells.AsReadOnly();
    }

    /// <summary>Parameterless ctor for loader round-trip reconstruction.</summary>
    internal WordRow()
    {
        _cells = new List<WordCell>();
        Cells = _cells.AsReadOnly();
    }

    /// <summary>Appends a cell with the given text and returns the row for chaining.</summary>
    public WordRow AddCell(string text)
    {
        _cells.Add(new WordCell(text ?? string.Empty));
        return this;
    }

    /// <summary>Appends a configured cell and returns the row for chaining.</summary>
    public WordRow AddCell(Action<WordCell> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var cell = new WordCell(string.Empty);
        configure(cell);
        _cells.Add(cell);
        return this;
    }
}
