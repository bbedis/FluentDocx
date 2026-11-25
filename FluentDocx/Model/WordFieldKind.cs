namespace FluentDocx.Model;

/// <summary>
/// The kinds of Word field a header/footer may embed. The enum is public so it can grow
/// (e.g. <c>Date</c>, <c>Time</c>) without a breaking change; only the implemented kinds
/// (<see cref="Page"/>, <see cref="NumPages"/>) are rendered by the serializers.
/// </summary>
public enum WordFieldKind
{
    /// <summary>The <c>PAGE</c> field — the current page number.</summary>
    Page,

    /// <summary>The <c>NUMPAGES</c> field — the total number of pages.</summary>
    NumPages,
}
