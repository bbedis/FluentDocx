using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;

namespace FluentDocx.Serialization;

/// <summary>
/// Repackages a saved <c>.docx</c> package into canonical bytes so that two saves
/// of the same logical document are identical by SHA-256 (E.0 — deterministic
/// serialisation, the prerequisite for signatures).
/// </summary>
/// <remarks>
/// <para>
/// The SDK owns the zip writer and exposes no control over two things it churns,
/// so this helper normalises both: the live DOS timestamp on every entry, and the
/// core-properties part, which the SDK names with a random GUID and references
/// from <c>_rels/.rels</c> with a random relationship id. Entry order and
/// compression are fixed here too, for the same reason.
/// </para>
/// <para>
/// What this helper deliberately does <em>not</em> touch: the relationship ids
/// in <c>word/_rels/document.xml.rels</c>. Those are referenced from content
/// (<c>r:id</c> in <c>document.xml</c>), so they are assigned deterministically
/// at the source — rewriting them here would desynchronise the references. The
/// package-level <c>_rels/.rels</c> ids are not referenced from content, so they
/// are safe to normalise here.
/// </para>
/// </remarks>
internal static class CanonicalPackage
{
    /// <summary>The earliest timestamp the zip format can represent.</summary>
    private static readonly DateTimeOffset FixedTimestamp = new(1980, 1, 1, 0, 0, 0, TimeSpan.Zero);

    /// <summary>The relationship namespace <c>_rels/.rels</c> lives in.</summary>
    private static readonly XNamespace Rel = "http://schemas.openxmlformats.org/package/2006/relationships";

    /// <summary>The core-properties relationship type, the one whose id and target are normalised.</summary>
    private const string CorePropertiesType =
        "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";

    /// <summary>
    /// The fixed part name the GUID-named core-properties part is renamed to. The
    /// <c>.psmdcp</c> extension is kept, because <c>[Content_Types].xml</c>
    /// declares the content type by extension — renaming the extension would give
    /// the part the wrong one.
    /// </summary>
    private const string CorePropertiesPart = "package/services/metadata/core-properties/core.psmdcp";

    /// <summary>The fixed relationship id for the core-properties relationship.</summary>
    private const string CorePropertiesId = "rIdCoreProperties";

    /// <summary>
    /// Repackages <paramref name="source"/> into canonical bytes on
    /// <paramref name="target"/>. Neither stream is disposed; the caller owns both.
    /// </summary>
    /// <exception cref="ArgumentNullException">Either stream is <see langword="null"/>.</exception>
    public static void Repackage(Stream source, Stream target)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(target);

        using var read = new ZipArchive(source, ZipArchiveMode.Read, leaveOpen: true);

        // The SDK names the core-properties part with a random GUID. Find it so
        // the entry can be renamed and the _rels/.rels reference rewritten.
        var coreProperties = read.Entries.FirstOrDefault(IsCoreProperties);

        using (var write = new ZipArchive(target, ZipArchiveMode.Create, leaveOpen: true))
        {
            // Fixed order: ordinal by name. "[Content_Types].xml" sorts first
            // ("[" precedes "_" and the letters), which is where OPC expects it.
            foreach (var entry in read.Entries.OrderBy(e => e.FullName, StringComparer.Ordinal))
            {
                var name = ReferenceEquals(entry, coreProperties) ? CorePropertiesPart : entry.FullName;
                var newEntry = write.CreateEntry(name, CompressionLevel.Optimal);
                newEntry.LastWriteTime = FixedTimestamp;

                using var from = entry.Open();

                if (entry.FullName == "_rels/.rels" && coreProperties is not null)
                    WriteNormalisedRelationships(from, newEntry);
                else
                {
                    using var to = newEntry.Open();
                    from.CopyTo(to);
                }
            }
        }

        target.Flush();
    }

    private static bool IsCoreProperties(ZipArchiveEntry entry)
        => entry.FullName.StartsWith("package/services/metadata/core-properties/", StringComparison.Ordinal)
           && entry.FullName.EndsWith(".psmdcp", StringComparison.Ordinal);

    /// <summary>
    /// Copies <c>_rels/.rels</c>, giving the core-properties relationship a fixed
    /// id and a fixed target. Every other relationship is copied unchanged — the
    /// officeDocument id is already deterministic from the source.
    /// </summary>
    private static void WriteNormalisedRelationships(Stream from, ZipArchiveEntry newEntry)
    {
        var xml = XDocument.Load(from);

        foreach (var relationship in xml.Root?.Elements(Rel + "Relationship") ?? [])
        {
            if ((string?)relationship.Attribute("Type") == CorePropertiesType)
            {
                relationship.SetAttributeValue("Id", CorePropertiesId);
                relationship.SetAttributeValue("Target", "/" + CorePropertiesPart);
            }
        }

        using var to = newEntry.Open();
        using var writer = XmlWriter.Create(to, new XmlWriterSettings
        {
            // UTF-8 without a BOM and no indentation: the same document must
            // produce the same bytes every time, and the SDK's declaration is
            // preserved by XDocument.
            Encoding = new System.Text.UTF8Encoding(false),
            Indent = false,
        });
        xml.Save(writer);
    }
}