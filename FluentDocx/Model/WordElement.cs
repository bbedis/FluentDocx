namespace FluentDocx.Model;

using QuestPDF.Infrastructure;

/// <summary>
/// Base type for every element that can appear in a <see cref="WordDocument"/>.
/// The in-memory document model is the single source of truth consumed by both
/// serializers (DOCX via Open XML SDK, PDF via QuestPDF).
/// </summary>
public abstract class WordElement
{
    /// <summary>Accepts a visitor for polymorphic dispatch.</summary>
    internal abstract void Accept(IElementVisitor visitor, IContainer? container);

    /// <summary>Applies (clones) this element to <paramref name="target"/> via polymorphism.
    /// Eliminates <c>switch(element)</c> in WordDocument — adding a new type only
    /// requires a new <c>ApplyTo</c>, never modifying the switch loop.</summary>
    internal abstract void ApplyTo(WordDocument target);
}
