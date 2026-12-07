namespace FluentDocx.Model;

/// <summary>
/// Visitor interface for the in-memory document model. Eliminates switch-on-type
/// dispatch from serializers and enables polymorphic serialization logic.
/// </summary>
/// <remarks>
/// The second parameter is the <see cref="IRenderTarget"/> the element is rendered onto, or
/// <see langword="null"/> when a serializer builds a package rather than a layout. It is
/// typed by the model, not by a layout library — see <see cref="IRenderTarget"/>.
/// </remarks>
internal interface IElementVisitor
{
    void Visit(WordParagraph paragraph, IRenderTarget? target);
    void Visit(WordTable table, IRenderTarget? target);
    void Visit(WordRule rule, IRenderTarget? target);
    void Visit(WordSection section, IRenderTarget? target);
    void Visit(WordImage image, IRenderTarget? target);
    void Visit(WordHyperlink hyperlink, IRenderTarget? target);
    void Visit(WordListItem listItem, IRenderTarget? target);
    void Visit(WordField field, IRenderTarget? target);
    void Visit(WordBookmark bookmark, IRenderTarget? target);
    void Visit(WordFootnote footnote, IRenderTarget? target);
    void Visit(WordEndnote endnote, IRenderTarget? target);
    void Visit(WordComment comment, IRenderTarget? target);
    void Visit(WordContentControl contentControl, IRenderTarget? target);
    void Visit(WordTableOfContents toc, IRenderTarget? target);
    void Visit(WordRevision revision, IRenderTarget? target);
}