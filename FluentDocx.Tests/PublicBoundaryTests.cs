using System.Reflection;
using FluentDocx.Model;

namespace FluentDocx.Tests;

/// <summary>
/// Guards the two rules that make the engine portable: the public API leaks no
/// serialization-library type, and <c>InternalsVisibleTo</c> is granted to the test
/// assembly alone.
/// </summary>
/// <remarks>
/// <para>
/// <c>FluentDocx.Samples</c> is the other half of this guard — it references
/// <c>FluentDocx</c> and nothing else, and has no <c>InternalsVisibleTo</c>, so the fact
/// that it compiles is itself the proof that the public surface is usable from outside.
/// It can only prove that about the members it happens to call. These tests cover the
/// whole surface, including the members Samples never touches.
/// </para>
/// <para>
/// Both rules come from <c>CLAUDE.md</c>: "The public API never leaks Open XML SDK,
/// PdfPig or SkiaSharp types", and "InternalsVisibleTo is granted to
/// FluentDocx.Tests only".
/// </para>
/// </remarks>
public class PublicBoundaryTests
{
    /// <summary>Namespaces that must not appear in a public signature.</summary>
    private static readonly string[] ForbiddenNamespaces =
    [
        "DocumentFormat.OpenXml",
        "PdfPig",
        "SkiaSharp",
        // FR-25: the HTML parser stops at Operations/HtmlImporter, so no AngleSharp type
        // may reach a public signature either.
        "AngleSharp",
    ];

    private static Assembly Library => typeof(WordDocument).Assembly;

    [Fact]
    public void NoPublicType_LivesInASerializationLibraryNamespace()
    {
        var offenders = Library.GetExportedTypes()
            .Where(t => ForbiddenNamespaces.Any(ns => t.FullName?.StartsWith(ns + ".", StringComparison.Ordinal) is true))
            .Select(t => t.FullName)
            .ToList();

        Assert.Empty(offenders);
    }

    [Fact]
    public void NoPublicMember_ExposesASerializationLibraryType()
    {
        var offenders = new List<string>();
        var inspected = 0;

        foreach (var type in Library.GetExportedTypes())
        {
            foreach (var member in type.GetMembers(BindingFlags.Public | BindingFlags.Instance | BindingFlags.Static))
            {
                inspected++;
                foreach (var leak in LeakedTypes(member))
                    offenders.Add($"{type.Name}.{member.Name} exposes {leak}");
            }
        }

        // A surface with nothing on it would make the assertion above vacuous.
        Assert.True(inspected > 100, $"Only {inspected} public members were inspected.");
        Assert.Empty(offenders);
    }

    [Fact]
    public void InternalsVisibleTo_IsGrantedToTheTestAssemblyOnly()
    {
        var granted = Library.GetCustomAttributesData()
            .Where(a => a.AttributeType.FullName == "System.Runtime.CompilerServices.InternalsVisibleToAttribute")
            .Select(a => a.ConstructorArguments[0].Value as string)
            .ToList();

        Assert.Equal(["FluentDocx.Tests"], granted);
    }

    /// <summary>
    /// The types a member exposes, unwrapped through arrays, by-ref and generics.
    /// </summary>
    private static IEnumerable<string> LeakedTypes(MemberInfo member)
    {
        foreach (var parameter in member switch
        {
            MethodBase method => method.GetParameters().Select(p => p.ParameterType),
            PropertyInfo property => new[] { property.PropertyType },
            FieldInfo field => new[] { field.FieldType },
            _ => Enumerable.Empty<Type>(),
        })
        {
            foreach (var leak in Unwrap(parameter))
                yield return leak;
        }

        if (member is MethodBase { IsGenericMethod: true } genericMethod)
        {
            foreach (var argument in genericMethod.GetGenericArguments())
            {
                foreach (var leak in Unwrap(argument))
                    yield return leak;
            }
        }
    }

    private static IEnumerable<string> Unwrap(Type type)
    {
        if (type.IsByRef || type.IsArray)
        {
            foreach (var leak in Unwrap(type.GetElementType()!))
                yield return leak;
            yield break;
        }

        if (type.IsGenericType)
        {
            foreach (var argument in type.GetGenericArguments())
            {
                foreach (var leak in Unwrap(argument))
                    yield return leak;
            }
            yield break;
        }

        if (type.Namespace is not null &&
            ForbiddenNamespaces.Any(ns => type.Namespace.StartsWith(ns + ".", StringComparison.Ordinal)))
        {
            yield return type.FullName ?? type.Name;
        }
    }
}