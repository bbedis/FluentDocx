namespace FluentDocx.Serialization;

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;

/// <summary>
/// Constructs the OOXML nodes for footnotes and endnotes
/// (ISO/IEC 29500-1 §17.4.2 footnotes, §17.11.2 endnotes).
/// </summary>
/// <remarks>
/// Single responsibility: pure node construction. It never touches the package, so
/// it can be reasoned about and tested on its own; the package-part lifecycle
/// (where these nodes are stored) belongs to <see cref="NotesPartWriter"/>.
/// </remarks>
internal static class NotesElementFactory
{
    /// <summary>
    /// The id Word reserves for the separator rule drawn above the first note.
    /// </summary>
    internal const int SeparatorId = -1;

    /// <summary>
    /// The id Word reserves for the separator drawn when notes continue onto a
    /// following page.
    /// </summary>
    internal const int ContinuationSeparatorId = 0;

    /// <summary>Creates the reserved separator footnote (id <see cref="SeparatorId"/>).</summary>
    public static Footnote CreateSeparatorFootnote()
        => CreateReservedFootnote(SeparatorId, FootnoteEndnoteValues.Separator, new SeparatorMark());

    /// <summary>Creates the reserved continuation-separator footnote (id <see cref="ContinuationSeparatorId"/>).</summary>
    public static Footnote CreateContinuationSeparatorFootnote()
        => CreateReservedFootnote(ContinuationSeparatorId, FootnoteEndnoteValues.ContinuationSeparator, new ContinuationSeparatorMark());

    /// <summary>Creates the reserved separator endnote (id <see cref="SeparatorId"/>).</summary>
    public static Endnote CreateSeparatorEndnote()
        => CreateReservedEndnote(SeparatorId, FootnoteEndnoteValues.Separator, new SeparatorMark());

    /// <summary>Creates the reserved continuation-separator endnote (id <see cref="ContinuationSeparatorId"/>).</summary>
    public static Endnote CreateContinuationSeparatorEndnote()
        => CreateReservedEndnote(ContinuationSeparatorId, FootnoteEndnoteValues.ContinuationSeparator, new ContinuationSeparatorMark());

    /// <summary>
    /// Creates a footnote holding <paramref name="text"/>, addressed by
    /// <paramref name="id"/> — the same id the inline reference uses.
    /// </summary>
    public static Footnote CreateFootnote(int id, string? text)
    {
        var note = new Footnote { Id = id };
        note.AppendChild(CreateTextParagraph(text));
        return note;
    }

    /// <summary>Creates an endnote holding <paramref name="text"/>, addressed by <paramref name="id"/>.</summary>
    public static Endnote CreateEndnote(int id, string? text)
    {
        var note = new Endnote { Id = id };
        note.AppendChild(CreateTextParagraph(text));
        return note;
    }

    /// <summary>
    /// Creates the inline body paragraph carrying a superscripted
    /// <c>w:footnoteReference</c> pointing at note <paramref name="id"/>.
    /// </summary>
    public static Paragraph CreateFootnoteReferenceParagraph(int id)
        => new Paragraph(CreateReferenceRun(new FootnoteReference { Id = id }));

    /// <summary>
    /// Creates the inline body paragraph carrying a superscripted
    /// <c>w:endnoteReference</c> pointing at note <paramref name="id"/>.
    /// </summary>
    public static Paragraph CreateEndnoteReferenceParagraph(int id)
        => new Paragraph(CreateReferenceRun(new EndnoteReference { Id = id }));

    /// <summary>
    /// Builds a run of superscripted text. Shared by the reference-mark builders.
    /// </summary>
    private static Run CreateReferenceRun(OpenXmlLeafElement reference)
        => new(
            new RunProperties(new VerticalTextAlignment { Val = VerticalPositionValues.Superscript }),
            reference);

    private static Footnote CreateReservedFootnote(int id, FootnoteEndnoteValues type, OpenXmlElement mark)
    {
        var note = new Footnote { Id = id, Type = type };
        note.AppendChild(new Paragraph(new Run(mark)));
        return note;
    }

    private static Endnote CreateReservedEndnote(int id, FootnoteEndnoteValues type, OpenXmlElement mark)
    {
        var note = new Endnote { Id = id, Type = type };
        note.AppendChild(new Paragraph(new Run(mark)));
        return note;
    }

    /// <summary>
    /// A paragraph containing the note text. <c>xml:space="preserve"</c> keeps
    /// leading/trailing whitespace that Word would otherwise trim.
    /// </summary>
    private static Paragraph CreateTextParagraph(string? text)
        => new Paragraph(new Run(new Text(text ?? string.Empty) { Space = SpaceProcessingModeValues.Preserve }));
}