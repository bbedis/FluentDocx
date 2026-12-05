namespace FluentDocx.Model;

/// <summary>
/// A Word field (e.g., PAGE, DATE, NUMPAGES, HYPERLINK).
/// Fields are placeholders that Word evaluates at render time.
/// </summary>
public sealed class WordField : WordElement
{
    /// <inheritdoc/>
    internal override void Accept(IElementVisitor visitor, QuestPDF.Infrastructure.IContainer? container) => visitor.Visit(this, container);

    /// <inheritdoc/>
    internal override void ApplyTo(WordDocument target)
    {
        var field = new WordField(Kind)
        {
            Switches = Switches,
            DisplayResult = DisplayResult,
        };
        target.AddElement(field);
    }

    /// <summary>The field kind (e.g., PAGE, DATE, NUMPAGES).</summary>
    public WordFieldKind Kind { get; }

    /// <summary>Field switches (e.g., "\* MERGEFORMAT", "\u 0001").</summary>
    public string Switches { get; set; } = string.Empty;

    /// <summary>Pre-computed display result, or null to let Word compute it.</summary>
    public string? DisplayResult { get; set; }

    /// <summary>
    /// Creates a PAGE field.
    /// </summary>
    public WordField()
    {
        Kind = WordFieldKind.Page;
    }

    /// <summary>
    /// Creates a field with the specified kind.
    /// </summary>
    public WordField(WordFieldKind kind)
    {
        Kind = kind;
    }

    /// <summary>Creates a PAGE field.</summary>
    public static WordField Page() => new(WordFieldKind.Page);

    /// <summary>Creates a NUMPAGES field.</summary>
    public static WordField NumPages() => new(WordFieldKind.NumPages);

    /// <summary>Creates a DATE field.</summary>
    public static WordField Date() => new(WordFieldKind.Date);

    /// <summary>Creates a TIME field.</summary>
    public static WordField Time() => new(WordFieldKind.Time);

    /// <summary>Creates an AUTHOR field.</summary>
    public static WordField Author() => new(WordFieldKind.Author);

    /// <summary>Creates a TEMPLATE field.</summary>
    public static WordField Template() => new(WordFieldKind.Template);

    /// <summary>Creates a HYPERLINK field.</summary>
    public static WordField Hyperlink(string url) => new(WordFieldKind.Hyperlink) { DisplayResult = url };
}
