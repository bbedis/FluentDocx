using System.Reflection;

namespace FluentDocx.Template;

/// <summary>
/// The data a template reads from: the document's data object, plus whatever an enclosing
/// <c>{{#each}}</c> has pushed on top of it.
/// </summary>
/// <remarks>
/// <para>
/// A name is looked up from the innermost object outward, so a token inside a loop resolves
/// against the item first and falls back to the document's data. That is what lets
/// <c>{{Label}}</c> work inside <c>{{#each Rows}}</c> while <c>{{Title}}</c> still resolves
/// outside it — and what lets a nested block see both.
/// </para>
/// <para>
/// Binding is by public property name, case-insensitive. An anonymous or named object works;
/// a dictionary does not, and neither does an index into a list.
/// </para>
/// </remarks>
internal sealed class TemplateScope
{
    private readonly IReadOnlyList<object> _stack;

    /// <summary>A scope rooted at <paramref name="root"/>.</summary>
    public TemplateScope(object root) => _stack = [root];

    private TemplateScope(IReadOnlyList<object> stack) => _stack = stack;

    /// <summary>A scope with <paramref name="item"/> on top.</summary>
    public TemplateScope Push(object item) => new([.. _stack, item]);

    /// <summary>
    /// Finds <paramref name="name"/> on the innermost object that declares it.
    /// </summary>
    /// <returns><see langword="true"/> if some object in the scope declares the name.</returns>
    public bool TryGet(string name, out object? value)
    {
        for (var i = _stack.Count - 1; i >= 0; i--)
        {
            var property = _stack[i].GetType().GetProperty(
                name, BindingFlags.Public | BindingFlags.Instance | BindingFlags.IgnoreCase);

            if (property is not null)
            {
                value = property.GetValue(_stack[i]);
                return true;
            }
        }

        value = null;
        return false;
    }
}