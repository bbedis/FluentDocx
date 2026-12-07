namespace FluentDocx.Model;

/// <summary>
/// Which side of a table a border is drawn on.
/// </summary>
/// <remarks>
/// <para>
/// <see cref="WordTable.Borders(WordBorder, WordColor)"/> draws one border on every side,
/// which is what a boxed table needs and all a ruled one can do. A section divider is a
/// line rather than a box, so a caller has to be able to name the side it means.
/// </para>
/// <para>
/// The inside lines are members here rather than an implementation detail of
/// <see cref="All"/>. That keeps <c>Borders(All, …)</c> and <c>Borders(…)</c> meaning the
/// same thing, and makes <c>Borders(Top | Bottom, …)</c> draw two rules with nothing
/// between them — which is what a caller who named two sides asked for.
/// </para>
/// </remarks>
[Flags]
public enum WordBorderSide
{
    /// <summary>No side at all.</summary>
    None = 0,

    /// <summary>The top edge.</summary>
    Top = 1,

    /// <summary>The left edge.</summary>
    Left = 2,

    /// <summary>The bottom edge.</summary>
    Bottom = 4,

    /// <summary>The right edge.</summary>
    Right = 8,

    /// <summary>The line running between two rows.</summary>
    InsideHorizontal = 16,

    /// <summary>The line running between two columns.</summary>
    InsideVertical = 32,

    /// <summary>Every side: the four edges and the two inside lines.</summary>
    All = Top | Left | Bottom | Right | InsideHorizontal | InsideVertical,
}