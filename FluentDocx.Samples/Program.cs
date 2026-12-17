using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using FluentDocx.Model;
using FluentDocx.Operations;
using FluentDocx.Serialization;

// ============================================================================
//  FluentDocx — the complete public API, driven from outside the solution
//
//  This project references FluentDocx and nothing else, and FluentDocx grants
//  InternalsVisibleTo to FluentDocx.Tests only. Every line below therefore
//  compiles against the public surface alone — which is the point. An engine
//  that can only be driven from inside its own solution is not an engine.
//
//  Artifacts land in ./samples-output/ so the repository root stays clean.
// ============================================================================

const string OutputDir = "samples-output";
Directory.CreateDirectory(OutputDir);

string Out(string name) => Path.Combine(OutputDir, name);

// Renders a document through the public serializer — the same bytes a save writes.
byte[] Render(WordDocument doc)
{
    using var ms = new MemoryStream();
    EngineOptions.Default.Docx().Serialize(doc, ms);
    return ms.ToArray();
}

// A self-signed test certificate, generated in memory — the signatures are real
// CMS/PKCS#7, only the signer is a throwaway.
X509Certificate2 SelfSignedCert()
{
    using var rsa = RSA.Create(2048);
    var request = new CertificateRequest(
        "CN=FluentDocx Samples", rsa, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
    return request.CreateSelfSigned(
        DateTimeOffset.UtcNow.AddDays(-1), DateTimeOffset.UtcNow.AddDays(365));
}

// One flipped bit — the tamper that verification must catch.
byte[] Tamper(byte[] bytes)
{
    var copy = (byte[])bytes.Clone();
    copy[copy.Length / 2] ^= 0x01;
    return copy;
}

// A 1x1 PNG, written to disk so the path-based image overloads have a file to read.
var pngBytes = Convert.FromBase64String(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAAC0lEQVQI12NgAAIABQAB" +
    "Nl7BcQAAAABJRU5ErkJggg==");
var pngPath = Out("sample.png");
await File.WriteAllBytesAsync(pngPath, pngBytes);

// ---------------------------------------------------------------------------
//  1. Creation — all four Create overloads
// ---------------------------------------------------------------------------
using var doc = WordDocument.Create(Out("report.docx"));          // Create(path)
var bare = WordDocument.Create();                                   // Create()
var configured = WordDocument.Create(EngineOptions.Default);        // Create(options)
var both = WordDocument.Create(Out("report-configured.docx"), EngineOptions.Default); // Create(path, options)

// ---------------------------------------------------------------------------
//  2. Document properties
// ---------------------------------------------------------------------------
doc.Properties(p =>
{
    p.Author   = "FluentDocx";
    p.Title    = "Complete API Reference";
    p.Subject  = "Public surface demonstration";
    p.Keywords = "docx, pdf, .NET";
    p.Created  = new DateTime(2026, 1, 1);
    p.Modified = DateTime.UtcNow;
});

// PropertiesModel is the read side of Properties(...).
Console.WriteLine($"Properties: {doc.PropertiesModel.Title} by {doc.PropertiesModel.Author}.");

// ---------------------------------------------------------------------------
//  3. Headings and paragraphs
// ---------------------------------------------------------------------------
doc.AddHeading("Complete API Reference", 1);
doc.AddParagraph("Every public method of FluentDocx, demonstrated in one file.");
doc.AddHeading("Levels", 2);
for (var level = 1; level <= 9; level++)
    doc.AddHeading($"Heading level {level}", level);

// ---------------------------------------------------------------------------
//  4. Paragraph formatting — the flat-property lambda
// ---------------------------------------------------------------------------
doc.AddHeading("Paragraph formatting", 2);
doc.AddParagraph(p => { p.Text = "Bold."; p.Bold = true; });
doc.AddParagraph(p => { p.Text = "Italic."; p.Italic = true; });
doc.AddParagraph(p => { p.Text = "Both."; p.Bold = true; p.Italic = true; });
doc.AddParagraph(p => { p.Text = "18pt Georgia."; p.FontSize = 18; p.FontName = "Georgia"; });
doc.AddParagraph(p =>
{
    p.Text = "Centred with spacing.";
    p.Alignment = WordAlignment.Center;
    p.SpacingBefore = 12;
    p.SpacingAfter = 6;
});
doc.AddParagraph(p => { p.Text = "Right."; p.Alignment = WordAlignment.Right; });
doc.AddParagraph(p => { p.Text = "Justified text runs to both margins across several words."; p.Alignment = WordAlignment.Justify; });
doc.AddParagraph(p => { p.Text = "Coloured."; p.Color = WordColor.FromHex("FF6600"); });

// The element type itself is public and constructible.
var standalone = new WordParagraph("Constructed directly.");
standalone.Bold = true;
standalone.HeadingLevel = 3;
doc.AddElements([standalone]);

// ---------------------------------------------------------------------------
//  5. Multi-run paragraphs — per-span formatting
// ---------------------------------------------------------------------------
doc.AddHeading("Multi-run paragraphs", 2);
doc.AddParagraph(r =>
{
    r.Bold().Text("Bold, ");
    r.Italic().FontSize(12).Text("italic and smaller");
    r.Color(WordColor.Red).Text(", then red");
    r.FontName("Georgia").Text(", in Georgia");
    r.Text(". All in one paragraph.");
});
doc.AddParagraph(r =>
{
    r.Bold().Text("Span: ");
    r.Hyperlink("https://example.com").Text("(a hyperlinked span)");
});

// ---------------------------------------------------------------------------
//  6. Tables
// ---------------------------------------------------------------------------
doc.AddHeading("Tables", 2);

doc.AddTable(t =>
{
    t.AddRow("Product", "Q1", "Q2");
    t.AddRow("Widget", "$12,000", "$15,000");
});

doc.AddTable(t =>
{
    t.AddRow(row =>
    {
        row.AddCell(c => { c.Bold = true; c.Text = "Feature"; });
        row.AddCell(c => { c.Text = "Status"; c.VerticalAlignment = WordVerticalAlignment.Center; });
        row.AddCell("Notes");
    });
    t.AddRow(row =>
    {
        row.AddCell("Shaded");
        row.AddCell(c => { c.Text = "Yes"; c.ShadeColor = WordColor.GrayLight; });
        row.AddCell(c => { c.Text = "Spanning"; c.ColSpan = 2; c.CellBorder = WordBorder.Single; c.CellBorderColor = WordColor.Black; });
    });
    t.ColumnWidths(150, 80, 250);
    t.Borders(WordBorder.Single, WordColor.GrayDark);
    t.RepeatHeader();
});

// Rows and cells are constructible on their own and can be handed to a table.
var manualRow = new WordRow();
manualRow.AddCell("Manual");
manualRow.AddCell(c => { c.Bold = true; c.Text = "row"; });
doc.AddTable(t => t.AddRow(new WordRow([new WordCell("Pre-built")])));
doc.AddTable(t => t.AddRow(manualRow));

// A cell carries its own elements.
doc.AddTable(t => t.AddRow(row => row.AddCell(c =>
{
    c.Text = "A cell holding a nested paragraph.";
    c.Elements.Add(new WordParagraph("Nested in the cell."));
})));

// ---------------------------------------------------------------------------
//  7. Hyperlinks
// ---------------------------------------------------------------------------
doc.AddHeading("Hyperlinks", 2);
doc.AddHyperlink("FluentDocx", "https://example.com");

// ---------------------------------------------------------------------------
//  8. Lists
// ---------------------------------------------------------------------------
doc.AddHeading("Lists", 2);
doc.AddBullet("A bulleted item.");
doc.AddNumber("A numbered item.");

// ---------------------------------------------------------------------------
//  9. Images — path, bytes, bytes with dimensions, and Rotation
// ---------------------------------------------------------------------------
doc.AddHeading("Images", 2);
doc.AddImage(pngPath, widthPt: 24);                       // AddImage(path, widthPt)
doc.AddImage(pngBytes, "png");                              // AddImage(bytes, format)
doc.AddImage(pngBytes, "png", widthPt: 18, heightPt: 18);  // AddImage(bytes, format, w, h)

var image = new WordImage(pngPath, 20);                    // WordImage(path, sizePt)
Console.WriteLine($"Image: {image.Format} {image.WidthPt}x{image.HeightPt}pt, rotation {image.RotationDeg}.");
doc.AddElements([new WordImage(pngBytes, "png").Rotation(90)]);

// ---------------------------------------------------------------------------
//  10. Named styles
// ---------------------------------------------------------------------------
doc.AddHeading("Named styles", 2);
doc.Style("TitleLarge", s =>
{
    s.Bold = true;
    s.Italic = false;
    s.FontSize = 20;
    s.FontName = "Georgia";
    s.Color = WordColor.Blue;
    s.Alignment = WordAlignment.Center;
});
doc.AddParagraph(p => { p.Text = "Styled."; p.StyleName = "TitleLarge"; });

// ---------------------------------------------------------------------------
//  11. Header and footer
// ---------------------------------------------------------------------------
doc.Header(h => h.AlignCenter().Text("Report  |  page numbering active"));
doc.Footer(f => f.AlignRight().Text("Page ").PageNumber().Text(" of ").TotalPages());
doc.Footer(f => f.AlignLeft().Text("Left-aligned footer."));

// ---------------------------------------------------------------------------
//  12. Section breaks and page orientation
// ---------------------------------------------------------------------------
doc.AddSection();
doc.AddParagraph("Content after a section break, on a fresh page.");
doc.Landscape();
doc.AddParagraph("This page is landscape.");
doc.Portrait();
doc.AddParagraph("And back to portrait.");

// The same per-section layout authored through the page-setup surface: the break
// states the section it ends, and the pages around it keep the setup they had.
doc.AddSection(s => s.Landscape().Margins(72, 72, 72, 72));
doc.AddParagraph("A landscape section, stated by its own break.");
doc.PageSetup(p => p.Portrait().HeaderDistance(36));
doc.AddParagraph("Back to portrait, through the document-global setup.");

// A section of a document that already exists is stated by its index — zero-based,
// the last index being the document-global statement.
doc.PageSetup(1, s => s.Portrait());
doc.AddParagraph("Section 1, restated through its index.");

// ---------------------------------------------------------------------------
//  13. Watermark
// ---------------------------------------------------------------------------
doc.SetWatermark("DRAFT", WordColor.GrayLight, 60);
doc.AddParagraph("A watermarked page.");
doc.ClearWatermark();

var watermark = new WordWatermark { Text = "DIRECT", Color = WordColor.Gray, FontSize = 48 };
Console.WriteLine($"Watermark: \"{watermark.Text}\" at {watermark.FontSize}pt.");

// ---------------------------------------------------------------------------
//  14. Horizontal rules
// ---------------------------------------------------------------------------
doc.AddHeading("Horizontal rules", 2);
doc.AddRule(weight: 2, color: WordColor.Blue);
doc.AddParagraph("The line above is a blue 2pt rule.");
doc.AddRule(r => { r.Weight = 1; r.Color = WordColor.GrayDark; });
doc.AddParagraph("The line above is a thin gray rule (configured via lambda).");

// ---------------------------------------------------------------------------
//  15. Text highlights — highlight colour on runs and paragraphs
// ---------------------------------------------------------------------------
doc.AddHeading("Text highlights", 2);
doc.AddParagraph(r => r.Highlight(WordHighlight.Yellow).Text("Yellow background"));
doc.AddParagraph(r => r.Highlight(WordHighlight.Green).Text("Green background"));
doc.AddParagraph(r => r.Highlight(WordHighlight.Magenta).Text("Magenta background"));
doc.AddParagraph(p => { p.Text = "Highlighted paragraph."; p.Highlight = WordHighlight.Cyan; });

// ---------------------------------------------------------------------------
//  16. Table of contents — a TOC field that Word populates on open
// ---------------------------------------------------------------------------
doc.AddHeading("Table of contents", 2);
doc.AddElements([new WordTableOfContents { MaxLevel = 3, Placeholder = "Click to update..." }]);

// ---------------------------------------------------------------------------
//  17. Structured document tags (content controls) — fillable form regions
// ---------------------------------------------------------------------------
doc.AddHeading("Content controls", 2);
doc.AddElements(
[
    new WordContentControl("customer_name", "Customer name", "Acme Corp"),
    new WordContentControl("invoice_date") { Alias = "Date" },
    new WordContentControl("plain_tag") { Text = "no alias, no constructor text" },
]);

// ---------------------------------------------------------------------------
//  18. Fields and bookmarks — reachable through AddElements
// ---------------------------------------------------------------------------
doc.AddHeading("Fields and bookmarks", 2);
doc.AddElements(
[
    WordField.Page(),
    WordField.NumPages(),
    WordField.Date(),
    WordField.Time(),
    WordField.Author(),
    WordField.Template(),
    WordField.Hyperlink("https://example.com"),
    new WordField(WordFieldKind.Seq) { Switches = "\\a", DisplayResult = "3" },
    new WordBookmark("anchor", "Bookmarked text."),
]);

// ---------------------------------------------------------------------------
//  15. Notes and comments
// ---------------------------------------------------------------------------
doc.AddHeading("Notes and comments", 2);
doc.AddFootnote("A footnote.");
doc.AddEndnote("An endnote.");
doc.AddComment("A comment.");
doc.AddComment(c =>
{
    c.Text = "An attributed comment.";
    c.Author = "Reviewer";
    c.Initials = "RV";
    c.Date = new DateTime(2026, 12, 1);
    c.CommentId = 42;
});

// The note and comment element types are public and constructible.
doc.AddElements(
[
    new WordFootnote("Constructed footnote.") { ReferenceNumber = 7 },
    new WordEndnote("Constructed endnote.") { ReferenceNumber = 3 },
]);

// ---------------------------------------------------------------------------
//  16. Template replacement
// ---------------------------------------------------------------------------
doc.AddHeading("Template replacement", 2);
using var template = WordDocument.Create(Out("template.docx"));
template.AddParagraph("Report for: {{Name}}");
template.AddParagraph("Year: {{Year}}");
template.Replace("Name", "Acme Corp");
template.Replace("Year", "2026");
template.Replace("Name", null);   // a null value removes the token
template.Save();

// ---------------------------------------------------------------------------
//  16b. ApplyTemplate — data binding, loops and conditionals
// ---------------------------------------------------------------------------
doc.AddHeading("ApplyTemplate", 2);

// A block is paragraph-level: its opener and closer each sit on a paragraph of their own,
// and those marker paragraphs are consumed. A block whose opener and closer share one
// paragraph is left as written rather than half-expanded.
using var blockTemplate = WordDocument.Create(Out("blocks.docx"));
blockTemplate.AddParagraph("Report: {{Title}}");
blockTemplate.AddParagraph("{{#each Rows}}");
blockTemplate.AddParagraph("- {{Label}}");
blockTemplate.AddParagraph("{{/each}}");
blockTemplate.AddParagraph("{{#if Flag}}");
blockTemplate.AddParagraph("Flagged.");
blockTemplate.AddParagraph("{{/if}}");

// InspectTemplate reports the constructs before rendering, so data can be checked
// against the template rather than against the output.
var schema = blockTemplate.InspectTemplate();
Console.WriteLine(
    $"Template schema: tokens [{string.Join(", ", schema.Tokens)}], " +
    $"loops [{string.Join(", ", schema.Loops)}], " +
    $"conditionals [{string.Join(", ", schema.Conditionals)}].");

blockTemplate.ApplyTemplate(new
{
    Title = "Quarterly",
    Flag = true,
    Rows = new[] { new { Label = "first" }, new { Label = "second" } },
});
blockTemplate.Save();

// ---------------------------------------------------------------------------
//  17. Batch rendering — one file per record
// ---------------------------------------------------------------------------
doc.AddHeading("Batch rendering", 2);

var records = new[] { new Record("Alpha", "R&D"), new Record("Beta", "Ops") };

template.Merge(records, (rec, target) => target.Replace("Name", rec.Name), Out("batch"), "docx");
await template.MergeAsync(records, (rec, target) =>
{
    target.Replace("Name", rec.Name);
    return Task.CompletedTask;
}, Out("batch-async"), "pdf");

// ---------------------------------------------------------------------------
//  18. Load, multi-document merge, append, redact
// ---------------------------------------------------------------------------
doc.AddHeading("Load, merge, append, redact", 2);

var firstPath = Out("merge-first.docx");
var secondPath = Out("merge-second.docx");
WordDocument.Create(firstPath)
    .Properties(p => p.Author = "First author")
    .AddParagraph("First document.")
    .Save();
WordDocument.Create(secondPath).AddParagraph("Second document.").Save();

var mergedFromFiles = WordDocument.Merge(firstPath, secondPath);
var mergedWithOptions = WordDocument.Merge(EngineOptions.Default, firstPath, secondPath);
var mergedAsync = await WordDocument.MergeAsync(firstPath, secondPath);
var mergedAsyncWithOptions = await WordDocument.MergeAsync(EngineOptions.Default, firstPath, secondPath);

// Append is the in-memory counterpart of Merge.
using var appended = WordDocument.Create();
appended.AddHeading("Appended", 1);
appended.Append(mergedFromFiles);
appended.SaveAs(Out("appended.docx"));

// Load — path, stream, and the options overloads.
var loadedFromPath = WordDocument.Load(firstPath);
var loadedFromPathWithOptions = WordDocument.Load(firstPath, EngineOptions.Default);
using (var bytes = new MemoryStream(await File.ReadAllBytesAsync(firstPath)))
{
    var loadedFromStream = WordDocument.Load(bytes);

    // Load reads the stream to its end, so the next one starts at the beginning.
    bytes.Seek(0, SeekOrigin.Begin);
    var loadedFromStreamWithOptions = WordDocument.Load(bytes, EngineOptions.Default);
    Console.WriteLine($"Loaded: {loadedFromStream.Elements.Count} and {loadedFromStreamWithOptions.Elements.Count} elements.");
}

var loadedAsync = await WordDocument.LoadAsync(firstPath);
var loadedAsyncWithOptions = await WordDocument.LoadAsync(firstPath, CancellationToken.None, EngineOptions.Default);

// Redact — the document's own redactor, chosen through EngineOptions.
var secretPath = Out("secret.docx");
WordDocument.Create(secretPath)
    .AddParagraph("CONFIDENTIAL — internal use only.")
    .AddParagraph("Safe public information.")
    .Save();

var redacted = WordDocument.Load(secretPath);
redacted.Redact(x => x == "CONFIDENTIAL");
redacted.SaveAs(Out("redacted.docx"));

// ---------------------------------------------------------------------------
//  19. Engine options — strategies are per document, not process-global
// ---------------------------------------------------------------------------
doc.AddHeading("Engine options", 2);

var options = EngineOptions.Default with
{
    Docx = () => new OpenXmlDocxSerializer(),
    Pdf = () => new SkiaPdfExporter(),
    DocxLoader = () => new OpenXmlDocxLoader(),
    Redactor = () => new RegexRedactor(@"\d+"),
};

using var withOptions = WordDocument.Create(Out("engine-options.docx"), options);
withOptions.AddParagraph("Order 12345 — the digits are redacted by the configured redactor.");
withOptions.Redact(x => x.Contains("12345"));
withOptions.Save();

// The four strategies are public and can be driven directly.
IDocxSerializer docxSerializer = new OpenXmlDocxSerializer();
IPdfExporter pdfExporter = new SkiaPdfExporter();
IDocxLoader docxLoader = new OpenXmlDocxLoader();
IDocxRedactor exactRedactor = new ExactMatchRedactor();
IDocxRedactor containsRedactor = new ContainsRedactor();
IDocxRedactor regexRedactor = new RegexRedactor(@"\s+");

using (var package = new MemoryStream())
{
    docxSerializer.Serialize(bare, package);
    Console.WriteLine($"Direct DOCX serialize: {package.Length} bytes.");
}

using (var pdf = new MemoryStream())
{
    pdfExporter.Export(bare, pdf);
    Console.WriteLine($"Direct PDF export: {pdf.Length} bytes.");
}

using (var source = new MemoryStream(await File.ReadAllBytesAsync(firstPath)))
{
    var extracted = docxLoader.ExtractProperties(source);
    Console.WriteLine($"Direct load: author \"{extracted.Author}\", title \"{extracted.Title}\".");
}

var redactionTarget = WordDocument.Create();
redactionTarget.AddParagraph("exact match only");
exactRedactor.Redact(redactionTarget, x => x == "exact match only");
containsRedactor.Redact(redactionTarget, x => x.Contains("match"));
regexRedactor.Redact(redactionTarget, x => true);

// ---------------------------------------------------------------------------
//  20. Saving — every route, sync and async
// ---------------------------------------------------------------------------
doc.AddHeading("Saving", 2);
doc.AddParagraph("Save() reuses the path from Create(path). SaveAs(path) routes by extension. SavePdf(path) forces PDF.");

await doc.SaveAsync();                       // -> samples-output/report.docx, async
await doc.SaveAsAsync(Out("report-async.docx"));
await doc.SavePdfAsync(Out("report-async.pdf"));
await bare.SaveAsAsync(Out("bare-async.pdf"));
await both.SavePdfAsync(Out("both-async.pdf"));

doc.Save();                 // -> samples-output/report.docx
doc.SaveAs(Out("report.pdf"));
doc.SavePdf(Out("report-forced.pdf"));

// ---------------------------------------------------------------------------
//  21. Compare — DocumentComparison between two documents
// ---------------------------------------------------------------------------
doc.AddHeading("Compare", 2);

var beforePath = Out("compare-before.docx");
var afterPath = Out("compare-after.docx");

WordDocument.Create(beforePath)
    .AddParagraph("Before state.")
    .AddBullet("One item")
    .Save();

WordDocument.Create(afterPath)
    .AddParagraph("After state.")           // text changed
    .AddBullet("One item")
    .AddBullet("Second item")              // element added
    .Save();

var comparison = WordDocument.Load(beforePath).CompareWith(WordDocument.Load(afterPath));
Console.WriteLine($"Identical: {comparison.IsIdentical}");
foreach (var change in comparison.Changed)   Console.WriteLine($"  changed: {change}");
foreach (var added in comparison.Added)      Console.WriteLine($"  +     : {added}");
foreach (var removed in comparison.Removed)  Console.WriteLine($"  -     : {removed}");

// ---------------------------------------------------------------------------
//  22. Split — divide a document at its section breaks
// ---------------------------------------------------------------------------
doc.AddHeading("Split", 2);

using var splitter = WordDocument.Create(Out("split-source.docx"));
splitter.AddParagraph("Section one content.");
splitter.AddSection();
splitter.AddParagraph("Section two content.");
splitter.AddSection();
splitter.AddParagraph("Section three content.");
splitter.Save();

var parts = WordDocument.Load(Out("split-source.docx")).SplitBySection();
Console.WriteLine($"Split into {parts.Count} parts:");
for (var i = 0; i < parts.Count; i++)
    Console.WriteLine($"  part {i}: {parts[i].Elements.Count} elements.");

// ---------------------------------------------------------------------------
//  23. Tracked changes — accept and reject
// ---------------------------------------------------------------------------
doc.AddHeading("Tracked changes", 2);

using var trackedDoc = WordDocument.Create(Out("tracked.docx"));
trackedDoc.AddParagraph("Original text.");
trackedDoc.AcceptTrackedChanges();
trackedDoc.Save();
Console.WriteLine($"Accepted tracked changes in {Out("tracked.docx")}.");

// A revision is an element like any other — it carries the kind, the text and the
// author. Accepting keeps an insertion as content; rejecting drops it.
using var rejectedDoc = WordDocument.Create(Out("tracked-rejected.docx"));
rejectedDoc.AddParagraph("Before ");
rejectedDoc.AddElements([new WordRevision(WordRevisionKind.Insertion, "the inserted words")]);
rejectedDoc.AddParagraph(" after.");
rejectedDoc.RejectTrackedChanges();
rejectedDoc.Save();
Console.WriteLine($"Rejected tracked changes in {Out("tracked-rejected.docx")}.");

// ---------------------------------------------------------------------------
//  24. Colours
// ---------------------------------------------------------------------------
doc.AddHeading("Colours", 2);
var fromHex = WordColor.FromHex("00FF00");
var fromRgb = WordColor.FromRgb(1, 2, 3);
doc.AddParagraph(p => { p.Text = $"From hex: {fromHex.Hex}."; p.Color = fromHex; });
doc.AddParagraph(p => { p.Text = $"From rgb: {fromRgb.Hex}."; p.Color = fromRgb; });
Console.WriteLine(
    $"FromHex(\"00FF00\") = R{fromHex.R} G{fromHex.G} B{fromHex.B}; " +
    $"FromRgb(1,2,3) = R{fromRgb.R} G{fromRgb.G} B{fromRgb.B}.");
Console.WriteLine(
    $"Named colours: Red={WordColor.Red.Hex} Blue={WordColor.Blue.Hex} Green={WordColor.Green.Hex} " +
    $"Black={WordColor.Black.Hex} White={WordColor.White.Hex} Gray={WordColor.Gray.Hex} " +
    $"GrayLight={WordColor.GrayLight.Hex} GrayDark={WordColor.GrayDark.Hex}.");

// ---------------------------------------------------------------------------
//  22. Element accessors — the model is readable from outside
// ---------------------------------------------------------------------------
Console.WriteLine($"Elements: {doc.Elements.Count}.");
foreach (var element in doc.Elements)
{
    switch (element)
    {
        case WordHyperlink link:
            Console.WriteLine($"  hyperlink: {link.Text} -> {link.Url}");
            break;
        case WordListItem item:
            Console.WriteLine($"  {(item.IsNumbered ? "numbered" : "bullet")}: {item.Text}");
            break;
        case WordParagraph paragraph when paragraph.HeadingLevel is not null:
            Console.WriteLine($"  heading {paragraph.HeadingLevel}: {paragraph.Text}");
            break;
    }
}

// ---------------------------------------------------------------------------
//  23. The element surface — every public type is reachable and readable
// ---------------------------------------------------------------------------
doc.AddHeading("Element surface", 2);

var field = new WordField(WordFieldKind.Seq);
var bookmark = new WordBookmark("name-only");
var footnote = new WordFootnote();
var endnote = new WordEndnote();
var blankParagraph = new WordParagraph();
var table = new WordTable();
var row = new WordRow();
var cell = new WordCell("A cell.");

field.Switches = "\\* MERGEFORMAT";
field.DisplayResult = "cached";
bookmark.Text = "Bookmark body.";
footnote.Text = "Footnote body.";
footnote.ReferenceNumber = 11;
endnote.Text = "Endnote body.";
blankParagraph.Text = "A paragraph with no runs yet.";
table.AddRow("a", "b");
row.AddCell(c => { c.FontSize = 11; c.Color = WordColor.Blue; });
table.AddRow(row);

doc.AddElements([field, bookmark, table]);

var sizedImage = new WordImage(pngBytes, "png", 10, 12);
Console.WriteLine(
    $"Field {field.Kind} switches '{field.Switches}'; bookmark '{bookmark.Name}'; " +
    $"footnote #{footnote.ReferenceNumber}; blank paragraph text '{blankParagraph.Text}'; " +
    $"table rows {table.Rows.Count}; row cells {row.Cells.Count}; " +
    $"image from path {new WordImage(pngPath).Data.Length} bytes; " +
    $"sized image {sizedImage.WidthPt}x{sizedImage.HeightPt}pt.");

// ---------------------------------------------------------------------------
//  25. Signatures — detached CMS/PKCS#7 over the package bytes (v7 Phase E)
// ---------------------------------------------------------------------------
using var signingCert = SelfSignedCert();

var signedDoc = WordDocument.Create();
signedDoc.AddHeading("Signed contract", 1);
signedDoc.AddParagraph("This package carries a detached signature beside it.");
signedDoc.SaveAs(Out("signed.docx"));

var signature = DocumentSignature.SignFile(Out("signed.docx"), signingCert);
File.WriteAllBytes(Out("signed.docx.cms"), signature);

// Deterministic saving (v7 §E.0) is what makes this work at all: a fresh save
// of the same logical document produces the same bytes, so the signature made
// over one save verifies against the other.
var freshBytes = Render(signedDoc);
Console.WriteLine(
    $"Signed verifies: {DocumentSignature.Verify(freshBytes, signature)}, " +
    $"tamper detected: {!DocumentSignature.Verify(Tamper(freshBytes), signature)}.");

// The same message over the same bytes, read back off the two files.
Console.WriteLine(
    $"VerifyFile: {DocumentSignature.VerifyFile(Out("signed.docx"), Out("signed.docx.cms"))}.");

// ---------------------------------------------------------------------------
//  26. Conversion — HTML and Markdown from the same document (v7 Phase F)
// ---------------------------------------------------------------------------
var convertible = WordDocument.Create();
convertible.Properties(p => { p.Title = "Converted"; p.Author = "Samples"; });
convertible.AddHeading("Converted", 1);
convertible.AddParagraph(r => { r.Bold().Text("bold"); r.Text(" and plain"); });
convertible.AddTable(t => t.AddRow("a", "b"));
convertible.AddBullet("bullet");
convertible.AddNumber("one");
convertible.AddHyperlink("a link", "https://example.com");

doc.AddHeading("Conversion (v7 Phase F)", 2);
var html = convertible.ToHtml();
var markdown = convertible.ToMarkdown();
File.WriteAllText(Out("converted.html"), html);
File.WriteAllText(Out("converted.md"), markdown);
Console.WriteLine($"Conversion: HTML {html.Length} chars, Markdown {markdown.Length} chars — written to disk.");

// ---------------------------------------------------------------------------
//  27. DOCX → image — the same pages the PDF engine writes, rasterised (v7 §G.2)
// ---------------------------------------------------------------------------
var images = doc.ToImages();
for (int i = 0; i < images.Count; i++)
    File.WriteAllBytes(Out($"report-page-{i + 1}.png"), images[i]);
Console.WriteLine($"Images: {images.Count} page(s) drawn as PNG — written to disk.");

// ---------------------------------------------------------------------------
//  28. Bundled fonts — the family this package ships, and what got swapped (v7 §G.4)
// ---------------------------------------------------------------------------
// The exporter is held so its substitutions can be read: EngineOptions.Pdf is a
// factory, and an instance let go has nothing to ask.
var fontExporter = new SkiaPdfExporter();
using var fontDoc = WordDocument.Create(EngineOptions.Default with { Pdf = () => fontExporter });
fontDoc.AddParagraph(r => r.FontName("Inter").Text("A family the package ships."));
fontDoc.AddParagraph(r => r.FontName("NonexistentFont12345").Text("A family no machine has."));
fontDoc.SavePdf(Out("fonts.pdf"));
Console.WriteLine(
    $"Fonts: substituted {fontExporter.Substitutions.Count} — " +
    $"{string.Join(", ", fontExporter.Substitutions)}.");

// ---------------------------------------------------------------------------
//  29. Paragraph layout — tab stops, line spacing, vertical text
// ---------------------------------------------------------------------------
doc.AddHeading("Paragraph layout", 2);

// A tab stop is a position in points and how text aligns against it. A literal
// '\t' in run text advances to the next one; the leader fills the gap.
doc.AddParagraph(p =>
{
    p.TabStops.Add(new WordTabStop(288, WordTabAlignment.Right, WordTabLeader.Dot));
    p.Text = "Chapter one\t288";
});

// The rule changes the unit of LineSpacing: a multiple of single spacing under
// Multiple, a height in points under Exactly and AtLeast.
doc.AddParagraph(p =>
{
    p.LineSpacing = 1.5;
    p.LineSpacingRule = WordLineSpacingRule.Multiple;
    p.Text = "One and a half spaced.";
});
doc.AddParagraph(p =>
{
    p.LineSpacing = 14;
    p.LineSpacingRule = WordLineSpacingRule.Exactly;
    p.Text = "Exactly fourteen points tall.";
});

// Where the text sits relative to the line. The run builder's Superscript() and
// Subscript() say the same thing per run; this says it for the paragraph.
doc.AddParagraph(p => { p.Text = "A superscript paragraph."; p.VerticalText = WordVerticalTextAlignment.Superscript; });
doc.AddParagraph(r => r.Superscript().Text("raised"));
doc.AddParagraph(r => r.Subscript().Text("lowered"));

Console.WriteLine("Paragraph layout: tab stops, line-spacing rules, vertical text.");

// ---------------------------------------------------------------------------
//  30. PDF → DOCX — reconstruct a model from a PDF (v7 §G.1)
// ---------------------------------------------------------------------------
// A reconstruction from glyph geometry, not a round-trip: a PDF carries geometry,
// not layout semantics, so what the reconstruction cannot state is recorded on
// LoadPdf rather than papered over.
using var fromPdf = WordDocument.LoadPdf(Out("report.pdf"));
using var fromPdfAsync = await WordDocument.LoadPdfAsync(Out("report.pdf"));
Console.WriteLine(
    $"LoadPdf: {fromPdf.Elements.Count} elements; " +
    $"LoadPdfAsync: {fromPdfAsync.Elements.Count} elements reconstructed.");

// ---------------------------------------------------------------------------
//  31. HTML and Markdown → DOCX — read a document back in (FR-25)
// ---------------------------------------------------------------------------
// The two names cannot be merged: Load* takes a file or bytes, From* takes markup
// in hand, and a path and a markup string are both a string — sniffing content to
// tell them apart would be a silent fallback.
doc.AddHeading("HTML and Markdown import (FR-25)", 2);

using var fromHtmlFile = WordDocument.LoadHtml(Out("converted.html"));
using var fromHtmlText = WordDocument.FromHtml("<h1>Imported</h1><p>With <strong>bold</strong>.</p>");
using var fromMarkdownFile = WordDocument.LoadMarkdown(Out("converted.md"));
using var fromMarkdownText = WordDocument.FromMarkdown("# Imported\n\n- a bullet\n");

// Load routes by extension, so the same two files reach the same importers.
using var routed = WordDocument.Load(Out("converted.md"));

// What the markup could not carry is recorded rather than dropped silently.
var untrusted = WordDocument.FromHtml("""
    <p>a</p>
    <img src="https://example.com/a.png" />
    <script>alert(1)</script>
    """);

Console.WriteLine(
    $"Import: HTML {fromHtmlFile.Elements.Count} elements from a file, " +
    $"{fromHtmlText.Elements.Count} from text; Markdown {fromMarkdownFile.Elements.Count} " +
    $"from a file, {fromMarkdownText.Elements.Count} from text; Load routed " +
    $"{routed.Elements.Count}; the untrusted document recorded {untrusted.LoadIssues.Count} issue(s).");

// ---------------------------------------------------------------------------
//  Done. `using` disposes every document above.
// ---------------------------------------------------------------------------
bare.Dispose();
configured.Dispose();
both.Dispose();

Console.WriteLine("OK");
Console.WriteLine($"Artifacts are in {Path.GetFullPath(OutputDir)}.");

internal sealed record Record(string Name, string Dept);