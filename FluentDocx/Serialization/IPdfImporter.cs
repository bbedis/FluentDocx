using FluentDocx.Model;

namespace FluentDocx.Serialization;

/// <summary>
/// Reads an existing <c>.pdf</c> and reconstructs its model into a <see cref="WordDocument"/>.
/// A strategy seam in the Strategy pattern, paired with <see cref="IDocxLoader"/> for
/// <c>.docx</c>: the contract names only model types, so no PDF-library type — PdfPig or
/// otherwise — can leak through it, and a caller may substitute their own importer without
/// changing <c>WordDocument.LoadPdf</c>.
/// </summary>
/// <remarks>
/// <para>
/// The default implementation (<c>PdfPigImporter</c>, over PdfPig) is internal: the public
/// surface is this interface plus <c>WordDocument.LoadPdf</c>, and the engine is reached
/// through the <see cref="EngineOptions.PdfImporter"/> seam. The seam exists so the engine
/// can be swapped later — another library, or a reader this project ships itself — without
/// the call site or the public surface changing.
/// </para>
/// <para>
/// PDF→DOCX is a reconstruction from glyph geometry, not a round-trip: a PDF carries
/// geometry, not layout semantics. What the reconstruction cannot state is recorded on
/// <c>WordDocument.LoadPdf</c> rather than papered over.
/// </para>
/// </remarks>
public interface IPdfImporter
{
    /// <summary>Reconstruct <paramref name="source"/> into <paramref name="target"/>.</summary>
    void Import(WordDocument target, System.IO.Stream source);
}