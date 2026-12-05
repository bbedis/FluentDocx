namespace FluentDocx.Abstractions;

/// <summary>
/// Contract for working with document form fields (text boxes, checkboxes, etc.).
/// </summary>
public interface IFormFieldEngine
{
    /// <summary>Gets all form fields in the document.</summary>
    IReadOnlyList<object> GetFields(object document);

    /// <summary>Sets the value of a form field.</summary>
    void SetFieldValue(object document, string fieldName, object value);

    /// <summary>Gets the value of a form field.</summary>
    object? GetFieldValue(object document, string fieldName);
}
