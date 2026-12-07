namespace FluentDocx.Serialization;

using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

/// <summary>
/// Owns the lazily-created footnotes and endnotes package parts, and hands out the
/// note ids used to key them.
/// </summary>
/// <remarks>
/// Single responsibility: package-part lifecycle. What a note node actually looks
/// like is <see cref="NotesElementFactory"/>'s job, which keeps this class to
/// "create the part once, seed it, number the notes".
/// </remarks>
internal sealed class NotesPartWriter
{
    private FootnotesPart? _footnotesPart;
    private EndnotesPart? _endnotesPart;

    // Sequential numbering for notes created without an explicit reference number.
    // Counters start at 0 and pre-increment, so the first auto note is 1 — the
    // ids Word reserves for its separators (-1 and 0) are never reused.
    private int _footnoteId;
    private int _endnoteId;

    /// <summary>
    /// Returns the footnotes root element, creating the part and seeding the two
    /// separator entries Word requires on first use.
    /// </summary>
    public Footnotes Footnotes(MainDocumentPart main)
    {
        ArgumentNullException.ThrowIfNull(main);

        if (_footnotesPart is null)
        {
            _footnotesPart = main.AddNewPart<FootnotesPart>();
            // A deterministic relationship id, so the same document always names
            // this part the same way (E.0 — deterministic serialisation).
            main.ChangeIdOfPart(_footnotesPart, "rIdFootnotes");
            var footnotes = new Footnotes();
            footnotes.AppendChild(NotesElementFactory.CreateSeparatorFootnote());
            footnotes.AppendChild(NotesElementFactory.CreateContinuationSeparatorFootnote());
            _footnotesPart.Footnotes = footnotes;
        }

        return _footnotesPart.Footnotes!;
    }

    /// <summary>
    /// Returns the endnotes root element, creating the part and seeding the two
    /// separator entries Word requires on first use.
    /// </summary>
    public Endnotes Endnotes(MainDocumentPart main)
    {
        ArgumentNullException.ThrowIfNull(main);

        if (_endnotesPart is null)
        {
            _endnotesPart = main.AddNewPart<EndnotesPart>();
            main.ChangeIdOfPart(_endnotesPart, "rIdEndnotes");
            var endnotes = new Endnotes();
            endnotes.AppendChild(NotesElementFactory.CreateSeparatorEndnote());
            endnotes.AppendChild(NotesElementFactory.CreateContinuationSeparatorEndnote());
            _endnotesPart.Endnotes = endnotes;
        }

        return _endnotesPart.Endnotes!;
    }

    /// <summary>
    /// Resolves the id for a footnote: an explicit <paramref name="requested"/> above
    /// zero wins, otherwise the next sequential number is allocated.
    /// </summary>
    /// <remarks>
    /// Keeping explicit ids is the caller's responsibility; this only guarantees that
    /// auto-numbered notes stay unique and never collide with the reserved ids.
    /// </remarks>
    public int NextFootnoteId(int requested) => requested > 0 ? requested : ++_footnoteId;

    /// <summary>Resolves the id for an endnote, as <see cref="NextFootnoteId"/> does for footnotes.</summary>
    public int NextEndnoteId(int requested) => requested > 0 ? requested : ++_endnoteId;
}