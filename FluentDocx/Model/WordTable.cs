namespace FluentDocx.Model;

/// <summary>
/// A table of <see cref="WordRow"/>s with v2 enhancements (borders, shading, widths).
/// </summary>
public sealed class WordTable : WordElement
{
    /// <inheritdoc/>
    internal override void Accept(IElementVisitor visitor, IRenderTarget? target) => visitor.Visit(this, target);

    /// <inheritdoc/>
    internal override void ApplyTo(DocumentModel target)
    {
        var t = new WordTable();
        foreach (var row in Rows)
        {
            t.AddRow(row.Cells.Select(c => c.Text).ToArray());
        }
        target.Add(t);
    }

    /// <summary>The rows in this table, in order. Mutable — external code can Add/Remove rows.</summary>
    public IList<WordRow> Rows => _rows;

    private readonly List<WordRow> _rows;

    /// <summary>
    /// The border drawn on each side, keyed by side. A side absent from this map has no
    /// line. Per-side rather than one style for the whole table, because a section divider
    /// is a line and not a box.
    /// </summary>
    internal IDictionary<WordBorderSide, SideBorder> BorderSides => _borders;

    private readonly Dictionary<WordBorderSide, SideBorder> _borders = new();

    /// <summary>
    /// The sides this enum names individually. <see cref="WordBorderSide.All"/> is a
    /// combination of them rather than a side of its own, so it is not listed here.
    /// </summary>
    private static readonly WordBorderSide[] DrawnSides =
    [
        WordBorderSide.Top,
        WordBorderSide.Left,
        WordBorderSide.Bottom,
        WordBorderSide.Right,
        WordBorderSide.InsideHorizontal,
        WordBorderSide.InsideVertical,
    ];

    /// <summary>Column widths in points. Empty = equal-width columns.</summary>
    internal IReadOnlyList<double> ColumnWidthValues => _columnWidths.AsReadOnly();
    private readonly List<double> _columnWidths = new();

    /// <summary>Whether the first row is a repeating header (rendered on each page).</summary>
    internal bool HasRepeatHeader { get; set; }

    /// <summary>
    /// The table's padding between cell borders and content, per side, in points.
    /// <see langword="null"/> means the table did not say — the style or the
    /// reader's default answers.
    /// </summary>
    public WordCellMargins? CellMargins { get; set; }

    /// <summary>
    /// The named style this table carries (<c>w:tblStyle</c>). A table style
    /// <em>is</em> a named style: the same <see cref="WordStyle"/> registry the
    /// paragraph styles live in, registered through
    /// <see cref="WordDocument.Style"/>, with no parallel registry of its own.
    /// </summary>
    public string? StyleName { get; set; }

    /// <summary>
    /// How the table is aligned on the page (<c>w:jc</c> in the table's
    /// properties). <see langword="null"/> means the table did not say — Word's
    /// default (left) answers.
    /// </summary>
    public WordTableAlignment? Alignment { get; set; }

    /// <summary>
    /// Whether column widths auto-adjust (<c>w:tblLayout</c>). <see langword="null"/>
    /// means the table did not say and no layout is emitted — Word's default
    /// answers; <see langword="true"/> emits <c>autofit</c>, <see langword="false"/>
    /// emits <c>fixed</c>. A plain bool would conflate "unset" with "off" and
    /// change every existing table's output, so this is nullable — the D2 lesson.
    /// </summary>
    public bool? Autofit { get; set; }

    /// <summary>
    /// How far the table is pushed off the left margin, in points, emitted as
    /// <c>w:tblInd</c>. <see langword="null"/> means the table did not say and sits on
    /// the margin; a loaded document that indented its table says so here, and losing
    /// it slides the table — and every line under it — back onto the margin.
    /// </summary>
    public double? Indentation { get; set; }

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

    /// <summary>
    /// Sets the same border on every side of the table — the boxed case, and the common
    /// one. Equivalent to passing <see cref="WordBorderSide.All"/>.
    /// </summary>
    public WordTable Borders(WordBorder style, WordColor? color = null)
        => Borders(WordBorderSide.All, style, color);

    /// <summary>
    /// Sets the border on the named sides only, leaving the sides not named as they were.
    /// </summary>
    /// <remarks>
    /// <para>
    /// Pass <see cref="WordBorder.None"/> as the style to draw no line on those sides —
    /// that is how a side is cleared once it has been drawn.
    /// </para>
    /// <para>
    /// The sides not named are untouched, so a table can be ruled one side at a time:
    /// <c>t.Borders(WordBorderSide.Top, WordBorder.Single).Borders(WordBorderSide.Bottom, WordBorder.Single)</c>
    /// draws two rules and nothing between them.
    /// </para>
    /// </remarks>
    /// <exception cref="ArgumentOutOfRangeException">
    /// <paramref name="sides"/> names no side, or carries a bit that is not a side.
    /// </exception>
    public WordTable Borders(WordBorderSide sides, WordBorder style, WordColor? color = null)
    {
        if (sides == WordBorderSide.None)
        {
            throw new ArgumentOutOfRangeException(
                nameof(sides), sides,
                "Name the sides to draw. WordBorderSide.None is not one of them.");
        }

        foreach (var side in DrawnSides)
        {
            if (sides.HasFlag(side))
                _borders[side] = new SideBorder(style, color);
        }

        return this;
    }
}
