namespace FluentDocx.Model;

/// <summary>
/// A section break: starts a new section on a new page. It is an additive element in the
/// flat <see cref="WordDocument.Elements"/> list. The DOCX serializer emits it as an
/// OOXML <c>w:sectPr</c> (SectionStart = nextPage); the PDF exporter renders it as a
/// <c>PageBreak()</c> so subsequent content begins on a fresh page.
/// </summary>
internal sealed class WordSection : WordElement
{
    /// <inheritdoc/>
    internal override void Accept(IElementVisitor visitor, QuestPDF.Infrastructure.IContainer? container) => visitor.Visit(this, container);

    /// <inheritdoc/>
    internal override void ApplyTo(DocumentModel target) => target.Add(new WordSection());
}
