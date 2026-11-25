namespace FluentDocx.Model;

/// <summary>
/// Base type for every element that can appear in a <see cref="WordDocument"/>.
/// The in-memory document model is the single source of truth consumed by both
/// serializers (DOCX via Open XML SDK, PDF via QuestPDF).
/// </summary>
public abstract class WordElement
{
}
