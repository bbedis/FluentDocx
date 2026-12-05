namespace FluentDocx.Abstractions;

/// <summary>
/// Visitor interface for the in-memory document model.
/// Enables polymorphic traversal of the element tree (serialization, validation, diffing)
/// without modifying the element classes themselves — Open/Closed Principle.
/// </summary>
/// <remarks>
/// Concrete implementations (in <c>FluentDocx</c>) cast <paramref name="element"/>
/// to specific types like <c>WordParagraph</c>, <c>WordTable</c>, etc.
/// The optional <paramref name="context"/> parameter carries renderer-specific state
/// (e.g., QuestPDF <c>IContainer</c> for PDF rendering).
/// </remarks>
public interface IElementVisitor
{
    /// <summary>Visits a paragraph element.</summary>
    void Visit(object element, object? context = null);

    /// <summary>Visits a table element.</summary>
    void VisitTable(object table, object? context = null);

    /// <summary>Visits a section element.</summary>
    void VisitSection(object section, object? context = null);

    /// <summary>Visits an image element.</summary>
    void VisitImage(object image, object? context = null);

    /// <summary>Visits a hyperlink element.</summary>
    void VisitHyperlink(object hyperlink, object? context = null);

    /// <summary>Visits a list item element.</summary>
    void VisitListItem(object listItem, object? context = null);
}
