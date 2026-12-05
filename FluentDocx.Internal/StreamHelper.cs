using System.IO;

namespace FluentDocx.Internal;

/// <summary>
/// Stream manipulation utilities.
/// </summary>
internal static class StreamHelper
{
    /// <summary>
    /// Reads all bytes from a stream, leaving the position at the end.
    /// </summary>
    public static byte[] ReadAllBytes(Stream stream)
    {
        ArgumentNullException.ThrowIfNull(stream);

        if (stream.CanSeek)
        {
            var previousPosition = stream.Position;
            stream.Position = 0;

            var buffer = new byte[stream.Length];
            var totalRead = 0;
            while (totalRead < buffer.Length)
            {
                var read = stream.Read(buffer, totalRead, buffer.Length - totalRead);
                if (read == 0)
                    break;
                totalRead += read;
            }

            stream.Position = previousPosition;
            return buffer;
        }

        using var ms = new MemoryStream();
        stream.CopyTo(ms);
        return ms.ToArray();
    }

    /// <summary>
    /// Reads all bytes from a stream into a new MemoryStream.
    /// </summary>
    public static MemoryStream ToMemoryStream(Stream stream)
    {
        ArgumentNullException.ThrowIfNull(stream);
        var ms = new MemoryStream();
        stream.CopyTo(ms);
        ms.Position = 0;
        return ms;
    }

    /// <summary>
    /// Copies a source stream to a target stream.
    /// </summary>
    public static void CopyTo(Stream source, Stream target, int bufferSize = 81920)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(target);
        source.CopyTo(target, bufferSize);
    }

    /// <summary>
    /// Creates a MemoryStream from a byte array.
    /// </summary>
    public static MemoryStream FromBytes(byte[] bytes)
    {
        ArgumentNullException.ThrowIfNull(bytes);
        return new MemoryStream(bytes);
    }

    /// <summary>
    /// Resets a stream to its beginning if it supports seeking.
    /// </summary>
    public static void ResetIfNeeded(Stream stream)
    {
        if (stream == null)
            throw new ArgumentNullException(nameof(stream));
        if (stream.CanSeek)
            stream.Position = 0;
    }
}
