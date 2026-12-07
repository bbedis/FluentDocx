namespace FluentDocx.Model;

/// <summary>
/// A horizontal rule — a line that divides a document, not a box around content.
/// </summary>
/// <remarks>
/// <para>
/// A section divider is a line. The alternative is a table with a border on one side,
/// which drags in that table's column geometry and padding and then renders differently
/// in <c>.docx</c> and <c>.pdf</c>. A rule is its own element, so each serializer draws
/// a line the way its own format draws one: <c>w:pBdr</c> in <c>.docx</c>, a horizontal
/// line in <c>.pdf</c>.
/// </para>
/// <para>
/// The weight and the colour are properties of the rule rather than of a theme lookup:
/// what a divider looks like belongs to the divider.
/// </para>
/// <para>
/// Vertical rhythm is not part of a rule. The space above and below it comes from the
/// paragraphs around it, which is the same arrangement the rest of the model uses.
/// </para>
/// </remarks>
public sealed class WordRule : WordElement
{
    /// <summary>
    /// The weight a rule has when the caller does not say — a hairline, the weight a
    /// section divider is usually drawn at.
    /// </summary>
    public const double DefaultWeightPt = 0.75;

    /// <inheritdoc/>
    internal override void Accept(IElementVisitor visitor, IRenderTarget? target) => visitor.Visit(this, target);

    /// <inheritdoc/>
    internal override void ApplyTo(DocumentModel target)
        => target.Add(new WordRule { Weight = Weight, Color = Color });

    private double _weight = DefaultWeightPt;

    /// <summary>The line's weight in points.</summary>
    /// <exception cref="ArgumentOutOfRangeException">The weight is negative.</exception>
    public double Weight
    {
        get => _weight;
        set => _weight = value < 0
            ? throw new ArgumentOutOfRangeException(
                nameof(value), value, "A rule's weight cannot be negative.")
            : value;
    }

    /// <summary>The line's colour. <see langword="null"/> means black.</summary>
    public WordColor? Color { get; set; }
}