using System.Reflection;
using SkiaSharp;

namespace FluentDocx.Rendering;

/// <summary>
/// The font families this package ships, so a document renders the same wherever it
/// runs: a machine without the family installed still draws it, because the face comes
/// out of the assembly rather than out of the font manager.
/// </summary>
/// <remarks>
/// <para>
/// SkiaSharp 4.159 exposes no registration API — <c>SKFontManager</c> has no
/// <c>RegisterAssembly</c> or <c>RegisterTypeface</c> — so a bundled face cannot be
/// added to the default manager's family list and <c>MatchFamily</c> will never name
/// it. The bundle is consulted <em>before</em> the manager instead, which is also what
/// keeps the render deterministic: the shipped face wins over a newer or older one the
/// machine happens to have.
/// </para>
/// <para>
/// Each family is read once into an <see cref="SKData"/> that lives for the process,
/// and every resolver builds its own <see cref="SKTypeface"/> from it — so the
/// resolver's existing dispose path still owns every face it hands out, and a face
/// handed to one export is never handed to the next.
/// </para>
/// </remarks>
internal static class BundledFonts
{
    /// <summary>
    /// The prefix the SDK gives the embedded font resources: the root namespace, then
    /// the folder they sit in.
    /// </summary>
    private const string ResourcePrefix = "FluentDocx.Fonts.";

    /// <summary>The shipped families, read once. Never disposed — a face is built from
    /// each entry for as long as the process runs.</summary>
    private static readonly Lazy<IReadOnlyList<Face>> Faces = new(Load);

    /// <summary>
    /// The shipped family names, for a caller that wants to know what the package
    /// carries rather than guess.
    /// </summary>
    internal static IReadOnlyCollection<string> Families =>
        Faces.Value.Select(static face => face.Family).Distinct(StringComparer.Ordinal).ToArray();

    /// <summary>
    /// The shipped face for a family, bold and italic — or null when the package
    /// carries none, and the system's families answer instead.
    /// </summary>
    /// <param name="familyName">The family the document names.</param>
    /// <param name="bold">Whether the face is bold.</param>
    /// <param name="italic">Whether the face is italic.</param>
    /// <returns>A fresh typeface, or null. Never one another caller already holds.</returns>
    /// <exception cref="ArgumentException"><paramref name="familyName"/> is null or empty.</exception>
    internal static SKTypeface? Match(string familyName, bool bold, bool italic)
    {
        ArgumentException.ThrowIfNullOrEmpty(familyName);

        foreach (var face in Faces.Value)
        {
            if (!string.Equals(face.Family, familyName, StringComparison.Ordinal))
                continue;

            if (face.Bold != bold || face.Italic != italic)
                continue;

            return SKTypeface.FromData(face.Data);
        }

        return null;
    }

    /// <summary>
    /// Reads every embedded font into an <see cref="SKData"/> and asks Skia what family
    /// and emphasis each one is. The family is read off the face rather than taken from
    /// the file name, so a font that names itself differently than its file still
    /// answers to the name it carries.
    /// </summary>
    private static IReadOnlyList<Face> Load()
    {
        var assembly = Assembly.GetExecutingAssembly();
        var faces = new List<Face>();

        foreach (var resource in assembly.GetManifestResourceNames()
                     .Where(name => name.StartsWith(ResourcePrefix, StringComparison.Ordinal))
                     .Order(StringComparer.Ordinal))
        {
            using var source = assembly.GetManifestResourceStream(resource)
                ?? throw new InvalidOperationException($"Embedded font '{resource}' did not open.");

            using var buffer = new MemoryStream();
            source.CopyTo(buffer);

            var data = SKData.CreateCopy(buffer.ToArray());
            using var probe = SKTypeface.FromData(data);

            // A resource that is not a font is skipped rather than fatal: the package
            // ships fonts, and one that Skia cannot read must not stop a document from
            // exporting — the system's families answer for it.
            if (probe is null)
                continue;

            faces.Add(new Face(data, probe.FamilyName, probe.IsBold, probe.IsItalic));
        }

        return faces;
    }

    /// <summary>One shipped face: its bytes, and what Skia says it is.</summary>
    /// <param name="Data">The font bytes, rooted for the process.</param>
    /// <param name="Family">The family the face names itself.</param>
    /// <param name="Bold">Whether the face is bold.</param>
    /// <param name="Italic">Whether the face is italic.</param>
    private sealed record Face(SKData Data, string Family, bool Bold, bool Italic);
}