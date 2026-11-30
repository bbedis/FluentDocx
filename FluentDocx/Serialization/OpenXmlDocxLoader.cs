using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Reads .docx via <c>DocumentFormat.OpenXml</c>. Implementation of <see cref="IDocxLoader"/>.
/// Parses paragraphs, headings, their formatting, and document properties.
/// Wraps each element extraction in try/catch to produce best-effort partial loads.
/// </summary>
public sealed class OpenXmlDocxLoader : IDocxLoader
{
    /// <inheritdoc />
    public void Load(WordDocument target, Stream source)
    {
        ArgumentNullException.ThrowIfNull(target);
        ArgumentNullException.ThrowIfNull(source);

        using var doc = WordprocessingDocument.Open(source, false);
        var mainPart = doc.MainDocumentPart;
        if (mainPart?.Document?.Body == null)
            return;

        foreach (Paragraph paragraph in mainPart.Document.Body.Elements<Paragraph>())
        {
            try
            {
                ExtractParagraph(target, paragraph);
            }
            catch
            {
                // Per-element failure: produce best-effort partial load.
            }
        }
    }

    /// <inheritdoc />
    public WordProperties ExtractProperties(Stream source)
    {
        ArgumentNullException.ThrowIfNull(source);

        var ms = new MemoryStream();
        source.CopyTo(ms);
        ms.Seek(0, SeekOrigin.Begin);

        using var doc = WordprocessingDocument.Open(ms, false);
        var props = new WordProperties();

        props.Author   = doc.PackageProperties.Creator;
        props.Title    = doc.PackageProperties.Title;
        props.Subject  = doc.PackageProperties.Subject;
        props.Keywords = doc.PackageProperties.Description;
        if (doc.PackageProperties.Created is DateTime?)
            props.Created = (DateTime)doc.PackageProperties.Created!;

        return props;
    }

    #region Paragraph Parsing

    private static void ExtractParagraph(WordDocument target, Paragraph paragraph)
    {
        var pPr = paragraph.ParagraphProperties;

        var textBuilder = new System.Text.StringBuilder();
        var hasBold   = false;
        var hasItalic = false;
        double? fontSize = null;
        string? fontName = null;
        int? headingLevel = null;
        WordAlignment? alignment = null;
        double? spacingBefore = null;
        double? spacingAfter = null;

        // Walk all runs to extract text and formatting.
        foreach (Run run in paragraph.Elements<Run>())
        {
            if (run.RunProperties is RunProperties rPr)
            {
                if (rPr.Bold is Bold)
                    hasBold = true;
                if (rPr.Italic is Italic)
                    hasItalic = true;
                if (rPr.FontSize is FontSize fontSizeElem && fontSizeElem.Val != null && int.TryParse(fontSizeElem.Val.ToString(), out var halfPoints))
                    fontSize = halfPoints / 2.0;
                if (rPr.RunFonts is RunFonts runFonts && runFonts.Ascii != null)
                    fontName = runFonts.Ascii.ToString();
            }

            foreach (Text textElement in run.Elements<Text>())
            {
                if (!string.IsNullOrEmpty(textElement.Text))
                    textBuilder.Append(textElement.Text);
            }
        }

        var text = textBuilder.ToString();

        // Determine heading level and alignment from paragraph properties.
        if (pPr is not null)
        {
            // Heading detection from style ID (e.g. "Heading1", "Heading2").
            string? sVal = pPr.ParagraphStyleId?.Val;

            if (!string.IsNullOrEmpty(sVal))
            {
                const string headingPrefix = "Heading";
                if (sVal.StartsWith(headingPrefix, StringComparison.OrdinalIgnoreCase))
                {
                    var levelStr = sVal.Substring(headingPrefix.Length);
                    if (int.TryParse(levelStr, out var level) && level >= 1 && level <= 9)
                        headingLevel = level;
                }
            }

            // Alignment detection — pattern-match the actual type.
            if (pPr.Justification is Justification j)
            {
                switch (j.Val?.ToString())
                {
                    case "center":
                        alignment = WordAlignment.Center;
                        break;
                    case "right":
                        alignment = WordAlignment.Right;
                        break;
                    case "both":
                        alignment = WordAlignment.Justify;
                        break;
                }
            }

            // Spacing detection (Before/After in twips).
            if (pPr.SpacingBetweenLines is SpacingBetweenLines spacing)
            {
                if (spacing.Before is StringValue before && before.Value != null && int.TryParse(before.Value.ToString(), out var beforeTwips))
                    spacingBefore = beforeTwips / 20.0;
                if (spacing.After is StringValue after && after.Value != null && int.TryParse(after.Value.ToString(), out var afterTwips))
                    spacingAfter = afterTwips / 20.0;
            }
        }

        // Create the WordParagraph.
        var wordParagraph = new WordParagraph(text);
        if (hasBold)   wordParagraph.Bold   = true;
        if (hasItalic) wordParagraph.Italic = true;
        wordParagraph.FontSize = fontSize;
        wordParagraph.FontName = fontName;
        wordParagraph.HeadingLevel = headingLevel;
        wordParagraph.Alignment = alignment;
        wordParagraph.SpacingBefore = spacingBefore;
        wordParagraph.SpacingAfter = spacingAfter;

        target.AddElement(wordParagraph);
    }

    #endregion
}
