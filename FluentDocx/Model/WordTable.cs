namespace FluentDocx.Model;

/// <summary>
/// A table of <see cref="WordRow"/>s.
/// </summary>
public sealed class WordTable : WordElement
{
    /// <summary>The rows in this table, in order.</summary>
    public IReadOnlyList<WordRow> Rows { get; }

    private readonly List<WordRow> _rows;

    internal WordTable()
    {
        _rows = new List<WordRow>();
        Rows = _rows.AsReadOnly();
    }

    /// <summary>
    /// Appends a row with the given cell texts and returns the table so calls can be
    /// chained: <c>t.AddRow("a", "b").AddRow("c", "d")</c>.
    ///
    /// <para>
    /// Deviation from the design doc's stated <c>WordRow AddRow(...)</c> signature:
    /// returning <see cref="WordTable"/> is what the plan's own tests require, since they
    /// chain <c>AddRow(...).AddRow(...)</c>. The appended row is still reachable via
    /// <see cref="Rows"/>.
    /// </para>
    /// </summary>
    public WordTable AddRow(params string[] cells)
    {
        _rows.Add(new WordRow(cells.Select(c => new WordCell(c ?? string.Empty))));
        return this;
    }
}
