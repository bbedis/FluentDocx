using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Footnote and endnote support: the model, the fluent API, DOCX serialization
/// (inline reference mark + notes part), PDF rendering, and load round-tripping.
/// </summary>
public class NotesTests
{
    private static byte[] Render(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Docx().Serialize(doc, ms);
        return ms.ToArray();
    }

    private static byte[] ExportPdf(WordDocument doc)
    {
        using var ms = new MemoryStream();
        EngineOptions.Default.Pdf().Export(doc, ms);
        return ms.ToArray();
    }

    #region Model

    [Fact]
    public void Footnote_Ctor_SetsText()
        => Assert.Equal("a note", new WordFootnote("a note").Text);

    [Fact]
    public void Footnote_NullText_CoercesToEmpty()
        => Assert.Equal(string.Empty, new WordFootnote(null!).Text);

    [Fact]
    public void Endnote_Ctor_SetsText()
        => Assert.Equal("an end", new WordEndnote("an end").Text);

    [Fact]
    public void Endnote_NullText_CoercesToEmpty()
        => Assert.Equal(string.Empty, new WordEndnote(null!).Text);

    [Fact]
    public void Append_Footnote_ClonesTextAndReferenceNumber()
    {
        var source = WordDocument.Create();
        source.AddElements([new WordFootnote("kept") { ReferenceNumber = 7 }]);

        var target = WordDocument.Create();
        target.Append(source);

        var footnote = Assert.Single(target.Elements.OfType<WordFootnote>());
        Assert.Equal("kept", footnote.Text);
        Assert.Equal(7, footnote.ReferenceNumber);
    }

    [Fact]
    public void Append_Endnote_ClonesTextAndReferenceNumber()
    {
        var source = WordDocument.Create();
        source.AddElements([new WordEndnote("kept") { ReferenceNumber = 3 }]);

        var target = WordDocument.Create();
        target.Append(source);

        var endnote = Assert.Single(target.Elements.OfType<WordEndnote>());
        Assert.Equal("kept", endnote.Text);
        Assert.Equal(3, endnote.ReferenceNumber);
    }

    #endregion

    #region Fluent API

    [Fact]
    public void AddFootnote_AddsElementAndChains()
    {
        var doc = WordDocument.Create();
        Assert.Same(doc, doc.AddFootnote("note"));
        Assert.Single(doc.Elements.OfType<WordFootnote>());
    }

    [Fact]
    public void AddEndnote_AddsElementAndChains()
    {
        var doc = WordDocument.Create();
        Assert.Same(doc, doc.AddEndnote("end"));
        Assert.Single(doc.Elements.OfType<WordEndnote>());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AddNote_NullText_Throws(bool endnote)
    {
        var doc = WordDocument.Create();
        Assert.Throws<ArgumentNullException>(() =>
            endnote ? doc.AddEndnote(null!) : doc.AddFootnote(null!));
    }

    #endregion

    #region DOCX serialization

    [Fact]
    public void Serialize_Footnote_EmitsFootnotesPartWithReservedSeparators()
    {
        var doc = WordDocument.Create();
        doc.AddFootnote("body note");

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var footnotes = d.MainDocumentPart!.FootnotesPart!.Footnotes!;

        // Word reserves id -1 (separator rule) and id 0 (continuation separator).
        var reserved = footnotes.Elements<Footnote>()
            .Where(f => f.Type is not null)
            .Select(f => f.Id!.Value)
            .OrderBy(id => id)
            .ToList();
        Assert.Equal([-1L, 0L], reserved);
    }

    [Fact]
    public void Serialize_Footnote_EmitsSuperscriptedReferenceMark()
    {
        var doc = WordDocument.Create();
        doc.AddFootnote("body note");

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var body = d.MainDocumentPart!.Document!.Body!;

        var reference = Assert.Single(body.Descendants<FootnoteReference>());
        Assert.Equal(1L, reference.Id!.Value);

        var run = reference.Ancestors<Run>().Single();
        var alignment = run.RunProperties!.VerticalTextAlignment!;
        Assert.Equal(VerticalPositionValues.Superscript, alignment.Val!.Value);
    }

    [Fact]
    public void Serialize_Footnote_WritesTextIntoNotesPart()
    {
        var doc = WordDocument.Create();
        doc.AddFootnote("the note text");

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var notes = d.MainDocumentPart!.FootnotesPart!.Footnotes!;

        var note = notes.Elements<Footnote>().Single(f => f.Type is null);
        Assert.Contains(note.Descendants<Text>(), t => t.Text == "the note text");
    }

    [Fact]
    public void Serialize_MultipleFootnotes_AreNumberedSequentially()
    {
        var doc = WordDocument.Create();
        doc.AddFootnote("first").AddFootnote("second").AddFootnote("third");

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var ids = d.MainDocumentPart!.FootnotesPart!.Footnotes!
            .Elements<Footnote>()
            .Where(f => f.Type is null)
            .Select(f => f.Id!.Value)
            .ToList();

        Assert.Equal([1L, 2L, 3L], ids);
    }

    [Fact]
    public void Serialize_ExplicitReferenceNumber_Wins()
    {
        var doc = WordDocument.Create();
        doc.AddElements([new WordFootnote("explicit") { ReferenceNumber = 42 }]);

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        var reference = Assert.Single(d.MainDocumentPart!.Document!.Body!.Descendants<FootnoteReference>());
        Assert.Equal(42L, reference.Id!.Value);
    }

    [Fact]
    public void Serialize_Endnote_EmitsEndnotesPartAndReferenceMark()
    {
        var doc = WordDocument.Create();
        doc.AddEndnote("end note");

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);

        var reserved = d.MainDocumentPart!.EndnotesPart!.Endnotes!
            .Elements<Endnote>()
            .Where(e => e.Type is not null)
            .Select(e => e.Id!.Value)
            .OrderBy(id => id)
            .ToList();
        Assert.Equal([-1L, 0L], reserved);

        var reference = Assert.Single(d.MainDocumentPart.Document!.Body!.Descendants<EndnoteReference>());
        Assert.Equal(1L, reference.Id!.Value);
    }

    [Fact]
    public void Serialize_FootnoteAndEndnote_DoNotShareNumbering()
    {
        var doc = WordDocument.Create();
        doc.AddFootnote("f").AddEndnote("e").AddFootnote("f2");

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);

        // Each part numbers independently: the second footnote is 2, not 3.
        var footnoteIds = d.MainDocumentPart!.FootnotesPart!.Footnotes!
            .Elements<Footnote>().Where(f => f.Type is null).Select(f => f.Id!.Value).ToList();
        Assert.Equal([1L, 2L], footnoteIds);

        var endnoteIds = d.MainDocumentPart.EndnotesPart!.Endnotes!
            .Elements<Endnote>().Where(e => e.Type is null).Select(e => e.Id!.Value).ToList();
        Assert.Equal([1L], endnoteIds);
    }

    [Fact]
    public void Serialize_NoNotes_OmitsNotesParts()
    {
        var doc = WordDocument.Create();
        doc.AddParagraph("no notes here");

        using var d = WordprocessingDocument.Open(new MemoryStream(Render(doc)), false);
        Assert.Null(d.MainDocumentPart!.FootnotesPart);
        Assert.Null(d.MainDocumentPart.EndnotesPart);
    }

    #endregion

    #region PDF

    [Fact]
    public void Pdf_Footnote_ProducesValidOutput()
    {
        var doc = WordDocument.Create();
        doc.AddFootnote("a note");

        var bytes = ExportPdf(doc);
        Assert.NotEmpty(bytes);
        Assert.Equal((byte)0x25, bytes[0]); // %PDF magic
    }

    [Fact]
    public void Pdf_Endnote_ProducesValidOutput()
    {
        var doc = WordDocument.Create();
        doc.AddEndnote("an endnote");

        var bytes = ExportPdf(doc);
        Assert.NotEmpty(bytes);
        Assert.Equal((byte)0x25, bytes[0]);
    }

    #endregion

    #region Load round-trip

    [Fact]
    public void Load_DocWithFootnote_RestoresFootnoteElement()
    {
        var source = WordDocument.Create();
        source.AddParagraph("text").AddFootnote("the note");

        using var rendered = new MemoryStream(Render(source));
        var loaded = WordDocument.Load(rendered);

        var footnote = Assert.Single(loaded.Elements.OfType<WordFootnote>());
        Assert.Equal("the note", footnote.Text);
        Assert.Equal(1, footnote.ReferenceNumber);
    }

    [Fact]
    public void Load_DocWithEndnote_RestoresEndnoteElement()
    {
        var source = WordDocument.Create();
        source.AddParagraph("text").AddEndnote("the endnote");

        using var rendered = new MemoryStream(Render(source));
        var loaded = WordDocument.Load(rendered);

        var endnote = Assert.Single(loaded.Elements.OfType<WordEndnote>());
        Assert.Equal("the endnote", endnote.Text);
        Assert.Equal(1, endnote.ReferenceNumber);
    }

    [Fact]
    public void Load_DocWithNotes_DoesNotRestoreSeparatorsAsElements()
    {
        var source = WordDocument.Create();
        source.AddFootnote("real note");

        using var rendered = new MemoryStream(Render(source));
        var loaded = WordDocument.Load(rendered);

        // The reserved separator entries carry a w:type and must not surface as notes.
        Assert.Single(loaded.Elements.OfType<WordFootnote>());
    }

    [Fact]
    public void Load_ReloadedFootnote_KeepsReferenceNumber()
    {
        var source = WordDocument.Create();
        source.AddElements([new WordFootnote("stable") { ReferenceNumber = 9 }]);

        using var rendered = new MemoryStream(Render(source));
        var loaded = WordDocument.Load(rendered);

        Assert.Equal(9, Assert.Single(loaded.Elements.OfType<WordFootnote>()).ReferenceNumber);
    }

    #endregion

    #region Notes part writer / element factory (internals)

    [Fact]
    public void NotesPartWriter_AutoIds_StartAtOneAndIncrement()
    {
        var writer = new NotesPartWriter();
        Assert.Equal(1, writer.NextFootnoteId(0));
        Assert.Equal(2, writer.NextFootnoteId(0));
        Assert.Equal(1, writer.NextEndnoteId(0));
    }

    [Fact]
    public void NotesPartWriter_ExplicitId_IsReturnedUnchanged()
    {
        var writer = new NotesPartWriter();
        Assert.Equal(5, writer.NextFootnoteId(5));
        Assert.Equal(6, writer.NextEndnoteId(6));
    }

    [Fact]
    public void NotesPartWriter_NegativeRequestedId_FallsBackToAutoNumbering()
    {
        var writer = new NotesPartWriter();
        Assert.Equal(1, writer.NextFootnoteId(-3));
    }

    [Fact]
    public void NotesPartWriter_Footnotes_CreatesPartOnceAndSeedsSeparators()
    {
        using var word = WordprocessingDocument.Create(new MemoryStream(), WordprocessingDocumentType.Document);
        var main = word.AddMainDocumentPart();
        var writer = new NotesPartWriter();

        var first = writer.Footnotes(main);
        var second = writer.Footnotes(main);

        Assert.Same(first, second);
        Assert.NotNull(main.FootnotesPart);
        Assert.Equal(2, first.Elements<Footnote>().Count());
    }

    [Fact]
    public void NotesPartWriter_Endnotes_CreatesPartOnceAndSeedsSeparators()
    {
        using var word = WordprocessingDocument.Create(new MemoryStream(), WordprocessingDocumentType.Document);
        var main = word.AddMainDocumentPart();
        var writer = new NotesPartWriter();

        var first = writer.Endnotes(main);
        var second = writer.Endnotes(main);

        Assert.Same(first, second);
        Assert.NotNull(main.EndnotesPart);
        Assert.Equal(2, first.Elements<Endnote>().Count());
    }

    [Fact]
    public void NotesPartWriter_NullMainPart_Throws()
    {
        var writer = new NotesPartWriter();
        Assert.Throws<ArgumentNullException>(() => writer.Footnotes(null!));
        Assert.Throws<ArgumentNullException>(() => writer.Endnotes(null!));
    }

    [Fact]
    public void NotesElementFactory_FootnoteReference_IsSuperscripted()
    {
        var paragraph = NotesElementFactory.CreateFootnoteReferenceParagraph(4);
        var reference = paragraph.Descendants<FootnoteReference>().Single();

        Assert.Equal(4L, reference.Id!.Value);
        Assert.Equal(
            VerticalPositionValues.Superscript,
            paragraph.Descendants<VerticalTextAlignment>().Single().Val!.Value);
    }

    [Fact]
    public void NotesElementFactory_EndnoteReference_PointsAtId()
        => Assert.Equal(
            8L,
            NotesElementFactory.CreateEndnoteReferenceParagraph(8).Descendants<EndnoteReference>().Single().Id!.Value);

    [Fact]
    public void NotesElementFactory_CreateFootnote_HoldsTextAndId()
    {
        var note = NotesElementFactory.CreateFootnote(3, "text");

        Assert.Equal(3L, note.Id!.Value);
        Assert.Null(note.Type);
        Assert.Equal("text", note.InnerText);
    }

    [Fact]
    public void NotesElementFactory_CreateFootnote_NullText_YieldsEmptyNote()
        => Assert.Empty(NotesElementFactory.CreateFootnote(1, null).InnerText);

    [Fact]
    public void NotesElementFactory_CreateEndnote_HoldsTextAndId()
    {
        var note = NotesElementFactory.CreateEndnote(5, "text");

        Assert.Equal(5L, note.Id!.Value);
        Assert.Equal("text", note.InnerText);
    }

    [Fact]
    public void NotesElementFactory_Separators_CarryReservedIdsAndTypes()
    {
        var separator = NotesElementFactory.CreateSeparatorFootnote();
        var continuation = NotesElementFactory.CreateContinuationSeparatorFootnote();

        Assert.Equal(-1L, separator.Id!.Value);
        Assert.Equal(FootnoteEndnoteValues.Separator, separator.Type!.Value);
        Assert.Equal(0L, continuation.Id!.Value);
        Assert.Equal(FootnoteEndnoteValues.ContinuationSeparator, continuation.Type!.Value);

        var endSeparator = NotesElementFactory.CreateSeparatorEndnote();
        var endContinuation = NotesElementFactory.CreateContinuationSeparatorEndnote();
        Assert.Equal(-1L, endSeparator.Id!.Value);
        Assert.Equal(0L, endContinuation.Id!.Value);
    }

    #endregion
}