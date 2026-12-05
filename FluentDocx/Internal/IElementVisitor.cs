using QuestPDF.Infrastructure;

namespace FluentDocx.Model;

/// <summary>
/// Visitor interface for the in-memory document model. Eliminates switch-on-type
/// dispatch from serializers and enables polymorphic serialization logic.
/// </summary>
internal interface IElementVisitor
{
    void Visit(WordParagraph paragraph, IContainer? container);
    void Visit(WordTable table, IContainer? container);
    void Visit(WordSection section, IContainer? container);
    void Visit(WordImage image, IContainer? container);
    void Visit(WordHyperlink hyperlink, IContainer? container);
    void Visit(WordListItem listItem, IContainer? container);
    void Visit(WordField field, IContainer? container);
    void Visit(WordBookmark bookmark, IContainer? container);
    void Visit(WordFootnote footnote, IContainer? container);
    void Visit(WordEndnote endnote, IContainer? container);
    void Visit(WordComment comment, IContainer? container);
}
