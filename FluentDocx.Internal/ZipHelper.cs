using System.IO;
using System.IO.Compression;

namespace FluentDocx.Internal;

/// <summary>
/// ZIP package utilities for DOCX file handling.
/// DOCX files are ZIP archives containing XML parts.
/// </summary>
internal static class ZipHelper
{
    /// <summary>
    /// Opens a ZIP archive for reading.
    /// </summary>
    public static ZipArchive OpenRead(Stream stream)
    {
        ArgumentNullException.ThrowIfNull(stream);
        return new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
    }

    /// <summary>
    /// Opens a ZIP archive for writing.
    /// </summary>
    public static ZipArchive OpenWrite(Stream stream)
    {
        ArgumentNullException.ThrowIfNull(stream);
        return new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true);
    }

    /// <summary>
    /// Opens a ZIP archive for updating (read + write).
    /// </summary>
    public static ZipArchive OpenUpdate(Stream stream)
    {
        ArgumentNullException.ThrowIfNull(stream);
        return new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true);
    }

    /// <summary>
    /// Reads all entries from a ZIP archive into a dictionary keyed by entry name.
    /// </summary>
    public static Dictionary<string, byte[]> ReadAllEntries(Stream stream)
    {
        ArgumentNullException.ThrowIfNull(stream);
        var result = new Dictionary<string, byte[]>(StringComparer.Ordinal);

        using var archive = OpenRead(stream);
        foreach (var entry in archive.Entries)
        {
            using var entryStream = entry.Open();
            using var ms = new MemoryStream();
            entryStream.CopyTo(ms);
            result[entry.FullName] = ms.ToArray();
        }

        return result;
    }

    /// <summary>
    /// Writes a set of file entries to a ZIP archive.
    /// </summary>
    public static void WriteEntries(Stream stream, IEnumerable<KeyValuePair<string, byte[]>> entries)
    {
        ArgumentNullException.ThrowIfNull(stream);
        ArgumentNullException.ThrowIfNull(entries);

        using var archive = OpenWrite(stream);
        foreach (var entry in entries)
        {
            var zipEntry = archive.CreateEntry(entry.Key, CompressionLevel.Fastest);
            using var entryStream = zipEntry.Open();
            entryStream.Write(entry.Value, 0, entry.Value.Length);
        }
    }
}
