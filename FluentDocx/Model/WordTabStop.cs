namespace FluentDocx.Model;

/// <summary>
/// One tab stop on a paragraph: where it sits and how text aligns against it.
/// </summary>
/// <remarks>
/// The position is in points, matching the model's unit convention
/// (<see cref="WordParagraph.FontSize"/>, <see cref="WordParagraph.LeftIndent"/>);
/// the serializer converts to the twips <c>w:tab</c> carries. A stop is a
/// value, not a behaviour — the paragraph's <c>TabStops</c> collection owns
/// when it is emitted.
/// </remarks>
public sealed class WordTabStop
{
    /// <summary>Where the stop sits, in points from the left margin.</summary>
    public double Position { get; }

    /// <summary>How text aligns against the stop.</summary>
    public WordTabAlignment Alignment { get; }

    /// <summary>
    /// The filler character drawn between the text and the stop.
    /// <see langword="null"/> means no leader was stated — spaces only.
    /// </summary>
    public WordTabLeader? Leader { get; }

    /// <summary>
    /// Creates a stop at <paramref name="position"/> points with the given
    /// alignment and, optionally, a leader.
    /// </summary>
    public WordTabStop(double position, WordTabAlignment alignment, WordTabLeader? leader = null)
    {
        Position = position;
        Alignment = alignment;
        Leader = leader;
    }
}