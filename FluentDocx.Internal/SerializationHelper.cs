using System.IO;
using System.Xml;
using System.Xml.Linq;

namespace FluentDocx.Internal;

/// <summary>
/// XML serialization utilities for Open XML parts.
/// </summary>
internal static class SerializationHelper
{
    /// <summary>
    /// Serializes an XDocument to a byte array.
    /// </summary>
    public static byte[] SerializeToBytes(XDocument document)
    {
        using var ms = new MemoryStream();
        document.Save(ms, SaveOptions.DisableFormatting);
        return ms.ToArray();
    }

    /// <summary>
    /// Serializes an XDocument to a string.
    /// </summary>
    public static string SerializeToString(XDocument document)
    {
        using var sw = new StringWriter();
        using var writer = XmlWriter.Create(sw, new XmlWriterSettings { OmitXmlDeclaration = true, Indent = false });
        document.Save(writer);
        return sw.ToString();
    }

    /// <summary>
    /// Loads an XDocument from a byte array.
    /// </summary>
    public static XDocument LoadFromBytes(byte[] bytes)
    {
        if (bytes == null || bytes.Length == 0)
            return new XDocument();

        using var ms = new MemoryStream(bytes);
        return XDocument.Load(ms, LoadOptions.None);
    }

    /// <summary>
    /// Loads an XDocument from a stream.
    /// </summary>
    public static XDocument LoadFromStream(Stream stream)
    {
        if (stream == null)
            throw new ArgumentNullException(nameof(stream));
        return XDocument.Load(stream, LoadOptions.None);
    }

    /// <summary>
    /// Creates a new XDocument with the specified root element and namespace.
    /// </summary>
    public static XDocument CreateWithNamespace(string localName, System.Xml.Linq.XNamespace ns)
    {
        return new XDocument(new XDeclaration("1.0", "utf-8", "yes"), new XElement(ns + localName));
    }
}
