namespace FluentDocx.Model;

/// <summary>
/// A table of <see cref="WordRow"/>s with v2 enhancements (borders, shading, widths).
/// </summary>
public sealed class WordTable : WordElement
{
    /// <inheritdoc/>
    internal override void Accept(IElementVisitor visitor, QuestPDF.Infrastructure.IContainer? container) => visitor.Visit(this, container);

    /// <inheritdoc/>
    internal override void ApplyTo(WordDocument target)
    {
        var t = new WordTable();
        foreach (var row in Rows)
        {
            t.AddRow(row.Cells.Select(c => c.Text).ToArray());
        }
        target.AddElement(t);
    }

    /// <summary>The rows in this table, in order. Mutable — external code can Add/Remove rows.</summary>
    public IList<WordRow> Rows => _rows;

    private readonly List<WordRow> _rows;

    /// <summary>Border style for the entire table (default null = no border).</summary>
    internal WordBorder? BorderStyle { get; set; }

    /// <summary>Border color (default black if not specified).</summary>
    internal WordColor? BorderColor { get; set; }

    /// <summary>Column widths in points. Empty = equal-width columns.</summary>
    internal IReadOnlyList<double> ColumnWidthValues => _columnWidths.AsReadOnly();
    private readonly List<double> _columnWidths = new();

    /// <summary>Whether the first row is a repeating header (rendered on each page).</summary>
    internal bool HasRepeatHeader { get; set; }

    public WordTable()
    {
        _rows = new List<WordRow>();
    }

    /// <summary>Appends the given pre-built row and returns the table for chaining.</summary>
    public void AddRow(WordRow row)
    {
        ArgumentNullException.ThrowIfNull(row);
        _rows.Add(row);
    }

    /// <summary>
    /// Appends a row with the given cell texts and returns the table so calls can be
    /// chained: <c>t.AddRow("a", "b").AddRow("c", "d")</c>.
    /// </summary>
    public WordTable AddRow(params string[] cells)
    {
        _rows.Add(new WordRow(cells.Select(c => new WordCell(c ?? string.Empty))));
        return this;
    }

    /// <summary>Appends a configured row and returns the table for chaining.</summary>
    public WordTable AddRow(Action<WordRow> configure)
    {
        ArgumentNullException.ThrowIfNull(configure);
        var row = new WordRow(Array.Empty<WordCell>());
        configure(row);
        _rows.Add(row);
        return this;
    }

    /// <summary>Marks the first row as a repeating header (repeated on each page in PDF).</summary>
    public WordTable RepeatHeader()
    {
        HasRepeatHeader = true;
        return this;
    }

    /// <summary>Sets column widths in points. If fewer values than columns, remaining columns get the last value.</summary>
    public WordTable ColumnWidths(params double[] widths)
    {
        _columnWidths.Clear();
        _columnWidths.AddRange(widths);
        return this;
    }

    /// <summary>Sets the border style for all cells in the table.</summary>
    public WordTable Borders(WordBorder style, WordColor? color = null)
    {
        BorderStyle = style;
        BorderColor = color;
        return this;
    }
}
