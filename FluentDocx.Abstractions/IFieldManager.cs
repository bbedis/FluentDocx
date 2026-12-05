namespace FluentDocx.Abstractions;

/// <summary>
/// Contract for managing document fields (TOC, PAGE, DATE, etc.).
/// </summary>
public interface IFieldManager
{
    /// <summary>Updates all fields in the document.</summary>
    void UpdateFields(object document);

    /// <summary>Adds a table of contents field.</summary>
    void AddTableOfContents(object document);

    /// <summary>Adds a page number field.</summary>
    void AddPageNumber(object document, string format = "Page {0}");
}
