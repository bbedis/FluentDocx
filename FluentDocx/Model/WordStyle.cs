namespace FluentDocx.Model;

/// <summary>
/// A named paragraph or character style. The document keeps a dictionary of these
/// (last call per name wins); the serializer writes them to styles.xml for DOCX
/// and resolves them to inline formatting for PDF.
/// </summary>
public sealed class WordStyle
{
    /// <summary>The style name, unique within the document.</summary>
    public string Name { get; }

    public bool? Bold { get; set; }
    public bool? Italic { get; set; }
    public double? FontSize { get; set; }
    public string? FontName { get; set; }
    public WordColor? Color { get; set; }
    public WordAlignment? Alignment { get; set; }

    internal WordStyle(string name) => Name = name;
}
