using FluentDocx.Model;

namespace FluentDocx.CvStudio.Tests;

/// <summary>
/// Reads a rendered CV back out of the document model, so a test can assert on what the
/// layout produced rather than on what it intended to produce.
/// </summary>
/// <remarks>
/// <para>
/// A paragraph in a CV is often nested in a table cell rather than sitting at the top level,
/// so a test that walks only <c>WordDocument.Elements</c> misses most of the document. These
/// helpers walk the whole tree.
/// </para>
/// </remarks>
internal static class CvDocumentInspection
{
    /// <summary>
    /// Every paragraph in the document — top level and nested in table cells, in document
    /// order.
    /// </summary>
    public static List<WordParagraph> Paragraphs(WordDocument document)
        => Collect(document.Elements);

    /// <summary>
    /// Counts the paragraphs whose text is exactly <paramref name="text"/>.
    /// </summary>
    public static int CountText(WordDocument document, string text)
        => Paragraphs(document).Count(paragraph => paragraph.FullText == text);

    /// <summary>Every paragraph's text in a cell, joined.</summary>
    public static string CellText(WordCell cell)
        => string.Join("\n", cell.Elements.OfType<WordParagraph>().Select(p => p.FullText));

    public static List<WordParagraph> Collect(IEnumerable<WordElement> elements)
    {
        var found = new List<WordParagraph>();

        foreach (var element in elements)
        {
            switch (element)
            {
                case WordParagraph paragraph:
                    found.Add(paragraph);
                    break;

                case WordTable table:
                    foreach (var row in table.Rows)
                        foreach (var cell in row.Cells)
                            found.AddRange(Collect(cell.Elements));
                    break;
            }
        }

        return found;
    }

    /// <summary>A path in the system temp directory, for a file a test writes and deletes.</summary>
    public static string TempPath(string extension)
        => Path.Combine(Path.GetTempPath(), $"cv-{Guid.NewGuid()}{extension}");

    public static void TryDelete(string path)
    {
        if (File.Exists(path))
            File.Delete(path);
    }
}