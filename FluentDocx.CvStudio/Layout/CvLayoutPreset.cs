namespace FluentDocx.CvStudio.Layout;

/// <summary>
/// Predefined CV layout archetypes.
/// </summary>
/// <remarks>
/// <para>
/// One archetype is implemented, and this enum now says so. It used to carry five more —
/// <c>Executive</c>, <c>SidebarLeft</c>, <c>SidebarRight</c>, <c>Compact</c> and
/// <c>Classic</c> — none of which had a renderer. Choosing one produced an error telling
/// the caller to register a renderer through <c>FluentCvBuilder.AddRenderer()</c>, a method
/// that did not exist, and <see cref="ILayoutRenderer"/> is internal, so no consumer could
/// have registered one either.
/// </para>
/// <para>
/// An enum value whose only behaviour is a misleading error is not a feature. Adding an
/// archetype back is additive — and it arrives with its renderer.
/// </para>
/// </remarks>
public enum CvLayoutPreset
{
    /// <summary>The reference template — the "Modern Professional" layout from the design spec.</summary>
    ReferenceTemplate,
}