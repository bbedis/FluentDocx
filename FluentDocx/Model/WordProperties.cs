namespace FluentDocx.Model;

/// <summary>
/// Document metadata (core.xml / app.xml for DOCX, PDF document properties).
/// </summary>
public sealed class WordProperties
{
    public string? Author { get; set; }
    public string? Title { get; set; }
    public string? Subject { get; set; }
    public string? Keywords { get; set; }
    public DateTime? Created { get; set; }
    public DateTime? Modified { get; set; }

    // --- D4.4: the metadata a .docx package carries and python-docx exposes ---

    /// <summary>The document's category (OPC <c>category</c>).</summary>
    public string? Category { get; set; }

    /// <summary>
    /// A description or abstract of the document (OPC <c>description</c>) —
    /// python-docx's <c>core_properties.comments</c>. Distinct from
    /// <see cref="Keywords"/>.
    /// </summary>
    public string? Comments { get; set; }

    /// <summary>Who last changed the document (OPC <c>lastModifiedBy</c>).</summary>
    public string? LastModifiedBy { get; set; }

    /// <summary>The document's revision number (OPC <c>revision</c>).</summary>
    public string? Revision { get; set; }

    /// <summary>The document's version (OPC <c>version</c>).</summary>
    public string? Version { get; set; }
}
