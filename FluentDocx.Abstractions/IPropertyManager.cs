namespace FluentDocx.Abstractions;

/// <summary>
/// Contract for managing document properties (metadata).
/// </summary>
public interface IPropertyManager
{
    /// <summary>Gets the document title.</summary>
    string? GetTitle(object document);

    /// <summary>Sets the document title.</summary>
    void SetTitle(object document, string title);

    /// <summary>Gets the document author.</summary>
    string? GetAuthor(object document);

    /// <summary>Sets the document author.</summary>
    void SetAuthor(object document, string author);

    /// <summary>Gets the creation date.</summary>
    System.DateTime? GetCreatedDate(object document);

    /// <summary>Gets the last modified date.</summary>
    System.DateTime? GetModifiedDate(object document);
}
