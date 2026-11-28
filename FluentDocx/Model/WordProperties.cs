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
}
