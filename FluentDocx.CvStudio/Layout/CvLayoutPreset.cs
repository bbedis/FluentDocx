namespace FluentDocx.CvStudio.Layout;

/// <summary>
/// Predefined CV layout archetypes.
/// </summary>
/// <remarks>
/// <para>
/// Every value here has a renderer, and that is the rule this enum was reduced to after it
/// carried five more — <c>Executive</c>, <c>SidebarLeft</c>, <c>SidebarRight</c>,
/// <c>Compact</c> and <c>Classic</c> — none of which had one. Choosing one produced an
/// error telling the caller to register a renderer through
/// <c>FluentCvBuilder.AddRenderer()</c>, a method that did not exist, and
/// <see cref="ILayoutRenderer"/> is internal, so no consumer could have registered one
/// either.
/// </para>
/// <para>
/// An enum value whose only behaviour is a misleading error is not a feature. Adding an
/// archetype is additive — and it arrives with its renderer, which is exactly what happened
/// when <see cref="SectionedTemplate"/> was added.
/// </para>
/// </remarks>
public enum CvLayoutPreset
{
    /// <summary>The reference template — the "Modern Professional" layout from the design spec.</summary>
    ReferenceTemplate,

    /// <summary>
    /// A single-column CV whose sections are divided by horizontal rules, with a tracked
    /// name, a two-column profile / contact row and a two-column skills / interests footer.
    /// </summary>
    SectionedTemplate,

    /// <summary>
    /// A CV with the name beside its contact details, a full-width summary, and a two-column
    /// body whose entries are marked with timeline dots.
    /// </summary>
    TimelineTemplate,
}