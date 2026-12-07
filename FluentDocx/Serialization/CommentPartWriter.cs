namespace FluentDocx.Serialization;

using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

/// <summary>
/// Owns the lazily-created comments package part and hands out the ids used to key
/// comments in it.
/// </summary>
/// <remarks>
/// Single responsibility: package-part lifecycle. What a comment node actually
/// looks like is <see cref="CommentElementFactory"/>'s job, mirroring the split
/// between <see cref="NotesPartWriter"/> and <see cref="NotesElementFactory"/>.
/// </remarks>
internal sealed class CommentPartWriter
{
    private WordprocessingCommentsPart? _part;

    // Sequential numbering for comments without an explicit id. Comment ids start
    // at 0 in Word, so the counter pre-increments from -1 to keep the first
    // auto-numbered comment at 0.
    private int _commentId = -1;

    /// <summary>
    /// Returns the comments root element, creating the part on first use. Unlike
    /// the notes parts there is nothing to seed — Word requires no reserved
    /// entries in a comments part.
    /// </summary>
    public Comments Comments(MainDocumentPart main)
    {
        ArgumentNullException.ThrowIfNull(main);

        if (_part is null)
        {
            _part = main.AddNewPart<WordprocessingCommentsPart>();
            // A deterministic relationship id, so the same document always names
            // this part the same way (E.0 — deterministic serialisation).
            main.ChangeIdOfPart(_part, "rIdComments");
            _part.Comments = new Comments();
        }

        return _part.Comments!;
    }

    /// <summary>
    /// Resolves the id for a comment: an explicit <paramref name="requested"/> of
    /// zero or above wins, otherwise the next sequential number is allocated.
    /// </summary>
    public int NextCommentId(int requested) => requested > 0 ? requested : ++_commentId;
}