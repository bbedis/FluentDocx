using System.IO;
using System.Text;
using System.Xml;

namespace FluentDocx.Internal;

/// <summary>
/// Shared XML utilities for reading/writing OOXML XML with namespace handling.
/// Used by OpenXmlDocxSerializer and OpenXmlDocxLoader.
/// </summary>
internal static class XmlHelper
{
    /// <summary>
    /// Creates a new <see cref="XmlWriter"/> with standard Open XML settings.
    /// </summary>
    public static XmlWriter CreateWriter(Stream stream)
    {
        var settings = new XmlWriterSettings
        {
            Encoding = Encoding.UTF8,
            Indent = false,
            CloseOutput = true,
            OmitXmlDeclaration = false,
        };
        return XmlWriter.Create(stream, settings);
    }

    /// <summary>
    /// Creates a new <see cref="XmlReader"/> with standard settings.
    /// </summary>
    public static XmlReader CreateReader(Stream stream)
    {
        var settings = new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit,
            CloseInput = true,
        };
        return XmlReader.Create(stream, settings);
    }

    /// <summary>
    /// Creates a new <see cref="XmlReader"/> from a string.
    /// </summary>
    public static XmlReader CreateReaderFromString(string xml)
    {
        var settings = new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit,
            CloseInput = true,
        };
        return XmlReader.Create(new StringReader(xml), settings);
    }

    /// <summary>
    /// Reads the inner XML of the current reader position.
    /// </summary>
    public static string ReadInnerXml(XmlReader reader)
    {
        if (reader == null)
            throw new ArgumentNullException(nameof(reader));
        if (!reader.Read())
            return string.Empty;
        return reader.ReadInnerXml();
    }

    /// <summary>
    /// Reads the entire content of an XML element as a string.
    /// </summary>
    public static string ReadElementContent(XmlReader reader)
    {
        if (reader == null)
            throw new ArgumentNullException(nameof(reader));
        return reader.ReadElementContentAsString();
    }

    /// <summary>
    /// Checks if the reader is at the end of the document.
    /// </summary>
    public static bool IsEof(XmlReader reader)
    {
        if (reader == null)
            throw new ArgumentNullException(nameof(reader));
        return reader.EOF;
    }
}
