using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Slides;

// Files of other programs on slides.
public sealed partial class SlideSteps
{
    void EmbeddedFiles()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(0, deck.Layouts[6].Part);
        var ships = "Ferry;Berths\r\nNorth;420\r\n"u8.ToArray();
        string Held(PresentationDocument d, uint on, string name) => d.Shape(on, name) is { Embedded: { } e } s
            ? $"{s.Kind} {e.ProgramId} {e.FileName} {(e.IsIcon ? "icon" : "picture")} {(e.ProgramId == "Package" ? Encoding.UTF8.GetString(e.Content ?? []).ReplaceLineEndings("|") : e.Content?.Length > 1000)}" : "none";
        Does("a file of any kind", deck, () => deck.AddEmbedded(slide, ships, "C:/ships/ferries.csv", 60, 60), d => Held(d, slide, "Object 1"), "Embedded Package ferries.csv icon Ferry;Berths|North;420|");
        using var book = Workbook.Create();
        book.Sheets[0]["A1"] = 42;
        Does("a workbook, shown by a picture", deck, () => deck.AddEmbedded(slide, book.ToArray(), "numbers.xlsx", 200, 60, Small), d => Held(d, slide, "Object 2"), "Embedded Excel.Sheet.12 Microsoft_Excel_Worksheet1.xlsx picture True");
        using var letter = WordDocument.New("Calibri", 11);
        Does("a Word document as an icon", deck, () => deck.AddEmbedded(slide, letter.ToArray(), "letter.docx", 340, 60), d => Held(d, slide, "Object 3"), "Embedded Word.Document.12 Microsoft_Word_Document1.docx icon True");
        Refused<ArgumentException>("a file without a name", () => deck.AddEmbedded(slide, ships, "folder/"));
        Refused<ArgumentException>("a picture that is none", () => deck.AddEmbedded(slide, ships, "ferries.csv", picture: ships));

        string Number(PresentationDocument d, uint on, string name) { using var held = Workbook.Open(d.Shape(on, name)!.Embedded!.Content!); return held.Sheets[0]["A1"].ToString(); }
        var copy = 0u;
        deck.Together(() => copy = deck.DuplicateSlide(slide));
        book.Sheets[0]["A1"] = 43;
        Does("the file of a copy is changed", deck, () => deck.Shape(copy, "Object 2")!.Embedded!.Update(book.ToArray()), d => $"{Number(d, slide, "Object 2")} {Number(d, copy, "Object 2")}", "42 43");
        Does("another text, and another picture", deck, () => deck.Shape(copy, "Object 1")!.Embedded!.Update("West;96\n"u8.ToArray(), Small), d => $"{Held(d, copy, "Object 1")} {Held(d, slide, "Object 1")}",
            "Embedded Package ferries.csv icon West;96| Embedded Package ferries.csv icon Ferry;Berths|North;420|");
        var files = Entries(deck, "ppt/embeddings/").Count();
        Does("an object goes with its file", deck, () => deck.Shape(copy, "Object 2")!.Delete(), d => $"{files - Entries(d, "ppt/embeddings/").Count()} {Held(d, copy, "Object 2")}", "1 none");
        deck.Undo();
        for (var i = 1; i <= 2; i++)
        {
            Asks($"Slides[{i}].Shapes[1].Type", 7);
            Asks($"Slides[{i}].Shapes[1].OLEFormat.ProgID", "Package");
            Asks($"Slides[{i}].Shapes[2].OLEFormat.ProgID", "Excel.Sheet.12");
            Asks($"Slides[{i}].Shapes[3].OLEFormat.ProgID", "Word.Document.12");
        }
        Keep("embedded", deck);

        // Those of PowerPoint, of today and of old.
        using var pictures = PresentationDocument.Open(Corpus("pictures"));
        var theirs = pictures.Slides.SelectMany(s => pictures.Objects(s.Id)).First(s => s.Embedded != null);
        Is("an object PowerPoint made", "Package True", $"{theirs.Embedded!.ProgramId} {theirs.Embedded.IsIcon}");
        Is("its file", "True True", $"{theirs.Embedded.FileName.Length > 0} {theirs.Embedded.Content?.Length > 0}");
        using var old = PresentationDocument.Open(Corpus("legacy-vml"));
        var sheet = old.Slides.SelectMany(s => old.Objects(s.Id)).First(s => s.Embedded != null);
        Does("an old one gets another picture", old, () => sheet.Embedded!.Update(book.ToArray(), Small), d => $"{d.Shape(sheet.Slide, sheet.Name)!.Embedded!.ProgramId} {Number(d, sheet.Slide, sheet.Name)}", "Excel.Sheet.12 43");
        Asks("Slides[1].Shapes[\"sheet\"].OLEFormat.ProgID", "Excel.Sheet.12");
        Keep("embedded-old", old);
    }
}
