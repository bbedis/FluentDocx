using FluentDocx.Model;

// FluentDocx — build-from-zero sample (v1 + v2 slice 1).
//
// Demonstrates the public API: create a document, add a heading/paragraph/table, a
// document-global header and a "Page X / Y" footer, a section break, then save to
// .docx (Open XML SDK) and .pdf (QuestPDF). No Microsoft Office, no system binary,
// no paid dependency.

using var document = WordDocument.Create("rapport.docx");

document
    .AddHeading("Rapport annuel", 1)
    .AddParagraph("Voici le rapport de l'année 2026.")
    .Header(h => h.AlignLeft().Text("Confidentiel"))
    .Footer(f => f.AlignRight().Text("Page ").PageNumber().Text(" / ").TotalPages())
    .AddHeading("Statistiques", 2)
    .AddTable(table =>
    {
        table.AddRow("Année", "Chiffre d'affaires");
        table.AddRow("2025", "150 000 €");
        table.AddRow("2026", "200 000 €");
    })
    .AddSection()
    .AddParagraph("Deuxième section.");

// Save() reuses the path from Create(path); SaveAs/SavePdf route by extension.
document.Save();           // -> rapport.docx (header/footer + PAGE/NUMPAGES fields + section)
document.SaveAs("rapport.pdf");

// v2 (deferred): document.Open("template.docx").Replace("{{year}}", "2026")...

Console.WriteLine("OK");
Console.WriteLine($"Wrote rapport.docx and rapport.pdf in {Directory.GetCurrentDirectory()}.");
