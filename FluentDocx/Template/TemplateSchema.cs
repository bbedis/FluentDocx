namespace FluentDocx.Template;

/// <summary>
/// What a template contains: the tokens it binds, the loops it repeats over and the
/// conditionals it tests.
/// </summary>
/// <remarks>
/// <para>
/// Reading this before rendering lets a caller check its data against the template instead
/// of discovering a missing name in the output — where an unbound token stays visible rather
/// than failing.
/// </para>
/// <para>
/// Each list holds distinct names in order of first appearance. A loop or conditional's name
/// is <em>not</em> repeated in <see cref="Tokens"/>: <c>{{#each Rows}}</c> names a loop, and
/// a plain <c>{{Rows}}</c> would name a token.
/// </para>
/// </remarks>
public sealed class TemplateSchema
{
    internal TemplateSchema(
        IReadOnlyList<string> tokens,
        IReadOnlyList<string> loops,
        IReadOnlyList<string> conditionals)
    {
        Tokens = tokens;
        Loops = loops;
        Conditionals = conditionals;
    }

    /// <summary>Token names the template binds, in order of first appearance.</summary>
    public IReadOnlyList<string> Tokens { get; }

    /// <summary>Names the template repeats over — the operands of its <c>{{#each}}</c> blocks.</summary>
    public IReadOnlyList<string> Loops { get; }

    /// <summary>Names the template tests — the operands of its <c>{{#if}}</c> blocks.</summary>
    public IReadOnlyList<string> Conditionals { get; }
}