using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using FreeSlate;

namespace XlsxCheck.Slides;

// Files whose shapes have the same id or none, and what was drawn with a pen.
public sealed partial class SlideSteps
{
    /// <summary>A file with one of its parts written otherwise.</summary>
    static byte[] Rewritten(byte[] file, string part, Func<string, string> change)
    {
        var text = change(Encoding.UTF8.GetString(Entry(file, part)));
        using var held = new MemoryStream();
        held.Write(file);
        using (var archive = new ZipArchive(held, ZipArchiveMode.Update, leaveOpen: true))
        {
            archive.GetEntry(part)!.Delete();
            using var to = archive.CreateEntry(part).Open();
            to.Write(Encoding.UTF8.GetBytes(text));
        }
        return held.ToArray();
    }

    void Ids()
    {
        byte[] file;
        using (var plain = PresentationDocument.Open(Corpus("text-basic")))
        {
            var slide = plain.AddSlide(0, plain.Layouts[6].Part);
            foreach (var (name, left) in new[] { ("One", 40), ("Two", 240), ("Three", 440), ("Four", 640) })
                plain.AddShape(slide, "rect", left, 60, 150, 90, name).Name = name;
            plain.Group(slide, plain.Shape(slide, "Three")!, plain.Shape(slide, "Four")!).Name = "Both";
            file = plain.ToArray();
        }
        // The second has the id of the first, the third the group's, the fourth none.
        string Part(byte[] bytes) { using var zip = new ZipArchive(new MemoryStream(bytes)); return zip.Entries.Single(e => e.FullName.StartsWith("ppt/slides/slide", StringComparison.Ordinal) && Encoding.UTF8.GetString(Entry(bytes, e.FullName)).Contains("\"Both\"", StringComparison.Ordinal)).FullName; }
        var part = Part(file);
        file = Rewritten(file, part, xml =>
        {
            string IdOf(string name) => Regex.Match(xml, $"id=\"(\\d+)\" name=\"{name}\"").Groups[1].Value;
            var (one, group) = (IdOf("One"), IdOf("Both"));
            xml = Regex.Replace(xml, "id=\"\\d+\" name=\"Two\"", $"id=\"{one}\" name=\"Two\"");
            xml = Regex.Replace(xml, "id=\"\\d+\" name=\"Three\"", $"id=\"{group}\" name=\"Three\"");
            return Regex.Replace(xml, "id=\"\\d+\" name=\"Four\"", "id=\"0\" name=\"Four\"");
        });
        using var deck = PresentationDocument.Open(file);
        string All(PresentationDocument d) => string.Join(' ', d.Objects(d.Slides[0].Id).SelectMany(s => s.Members.Prepend(s)).Select(s => $"{s.Name}:{s.Text}:{N(s.Left)}"));
        Is("shapes of one id are several", "One:One:40 Two:Two:240 Both::440 Three:Three:440 Four:Four:640", All(deck));
        Is("each has an id of its own", 5, deck.Objects(deck.Slides[0].Id).SelectMany(s => s.Members.Prepend(s)).Select(s => s.Id).Distinct().Count());
        Is("nothing is written for it", "", Other(file, deck.ToArray()));
        Does("another slide is changed", deck, () => deck.Objects(deck.Slides[1].Id)[0].Left += 10, d => N(d.Objects(d.Slides[1].Id)[0].Left - deck.Objects(deck.Slides[1].Id)[0].Left), "0");
        Is("the slide with them stays as it was", true, Entry(file, part).AsSpan().SequenceEqual(Entry(deck.ToArray(), part)));
        var two = deck.Shape(deck.Slides[0].Id, "Two")!;
        Does("the second is changed", deck, () => two.Left = 200, All, "One:One:40 Two:Two:200 Both::440 Three:Three:440 Four:Four:640");
        Does("a text of the third", deck, () => deck.Insert(deck.Shape(deck.Slides[0].Id, "Three")!.Paragraphs[0], 5, "!"), All, "One:One:40 Two:Two:200 Both::440 Three:Three!:440 Four:Four:640");
        Does("an effect for the second", deck, () => two.AddEffect(SlideEffectKind.Fade), d => string.Join(' ', d.Effects(d.Slides[0].Id).Select(e => e.Shape?.Name)), "Two");
        Does("a text box more", deck, () => deck.Together(() => deck.AddTextBox(deck.Slides[0].Id, 40, 200, 200, 30, "Five").Name = "Five"), d => string.Join(' ', d.Objects(d.Slides[0].Id).Select(s => s.Name)), "One Two Both Five");
        Does("the first goes", deck, () => deck.Shape(deck.Slides[0].Id, "One")!.Delete(), All, "Two:Two:200 Both::440 Three:Three!:440 Four:Four:640 Five:Five:40");
        Asks("Slides[1].Shapes.Count", 3);
        Asks("Slides[1].Shapes[\"Two\"].Left", 200);
        Asks("Slides[1].TimeLine.MainSequence[1].Shape.Name", "Two");
        Asks("Slides[1].Shapes[\"Both\"].GroupItems[\"Three\"].TextFrame.TextRange.Text", "Three!");
        Keep("ids", deck);

        // ---- Embedded objects whose pictures stand in a drawing of old shapes: PowerPoint shows a picture there that is not where its object is.
        using var old = PresentationDocument.Open(Corpus("legacy-vml"));
        var page = old.Slides[0].Id;
        int Drawings(PresentationDocument d) => Entries(d, "ppt/drawings/").Count(e => e.EndsWith(".vml", StringComparison.Ordinal));
        string Objects(PresentationDocument d, int at) => string.Join(" | ", d.Objects(d.Slides[at].Id).Where(s => s.Kind == SlideShapeKind.Embedded).Select(Told)) + " " + Drawings(d);
        Is("old objects", "Embedded 'sheet' 40,100 360x240 | Embedded 'cropped' 480,100 360x240 1", Objects(old, 0));
        Does("a text beside them changes nothing of them", old, () => old.Objects(page)[0].Left += 1, d => Objects(d, 0), "Embedded 'sheet' 40,100 360x240 | Embedded 'cropped' 480,100 360x240 1");
        Does("one is moved", old, () => old.Shape(page, "sheet")!.Place(60, 200, 300, 200), d => Objects(d, 0), "Embedded 'sheet' 60,200 300x200 | Embedded 'cropped' 480,100 360x240 1");
        uint next = 0;
        Does("one is copied to another slide", old, () => old.Together(() => old.Shape(page, "cropped")!.CopyTo(next = old.AddSlide(1, old.Layouts[6].Part))), d => Objects(d, 1), "Embedded 'cropped' 480,100 360x240 1");
        Does("one is placed by the older member", old, () => old.PlaceShape(page, old.Shape(page, "cropped")!, 480, 250, 360, 240), d => Objects(d, 0), "Embedded 'sheet' 60,200 300x200 | Embedded 'cropped' 480,250 360x240 0");
        Does("and one taken away", old, () => old.Shape(page, "sheet")!.Delete(), d => Objects(d, 0), "Embedded 'cropped' 480,250 360x240 0");
        Asks("Slides[1].Shapes.Count", 2);
        Asks("Slides[1].Shapes[\"cropped\"].Top", 250);
        Asks("Slides[1].Shapes[\"cropped\"].OLEFormat.ProgID", "Excel.Sheet.12");
        Asks("Slides[2].Shapes.Count", 1);
        Keep("old-objects", old);

        // ---- A slide with comments twice: its copy has none, and takes its own.
        using var talked = PresentationDocument.Open(Corpus("text-basic"));
        var said = talked.Slides[0].Id;
        talked.AddComment(said, "First", "Ann Example");
        uint twice = 0;
        string Talk(PresentationDocument d) => string.Join(" | ", d.Slides.Take(2).Select(s => string.Join(", ", d.Comments(s.Id).Select(c => c.Text))));
        Does("a slide with a comment is copied", talked, () => twice = talked.DuplicateSlide(said), Talk, "First | ");
        Does("the copy gets one", talked, () => talked.AddComment(twice, "Second", "Ann Example"), Talk, "First | Second");
        Is("each slide names its comments once", "1 1", string.Join(' ', Entries(talked, "ppt/slides/slide").Select(e => Encoding.UTF8.GetString(Entry(talked.ToArray(), e))).Select(x => Regex.Matches(x, "commentRel").Count).Where(n => n > 0)));
        Asks("Slides[1].Comments.Count", 1);
        Asks("Slides[2].Comments[1].Text", "Second");
        Keep("comments-twice", talked);

        // ---- Ink
        using var inked = PresentationDocument.Open(Corpus("ink"));
        SlideShape Ink(PresentationDocument d, int at) => d.Objects(d.Slides[0].Id).Where(s => s.Kind == SlideShapeKind.Ink).ElementAt(at);
        string Inks(PresentationDocument d) => string.Join(' ', d.Objects(d.Slides[0].Id).Where(s => s.Kind == SlideShapeKind.Ink).Select(Told));
        var had = Inks(inked);
        Is("what a pen drew is found", true, had.StartsWith("Ink 'Ink 1' 56.69,56.69 113.39x42.52 Ink 'Ink 2' 252.28,53.86 119.06x48.19", StringComparison.Ordinal));
        Does("ink is moved", inked, () => Ink(inked, 0).Place(70, 60, 200, 80), d => Told(Ink(d, 0)), "Ink 'Ink 1' 70,60 200x80");
        Does("ink is named", inked, () => inked.Together(() => (Ink(inked, 1).Name, Ink(inked, 1).Description) = ("Signature", "My name")), d => Told(Ink(d, 1)) + Ink(d, 1).Description, "Ink 'Signature' 252.28,53.86 119.06x48.19My name");
        var count = inked.Objects(inked.Slides[0].Id).Count;
        Does("ink is copied", inked, () => Ink(inked, 0).CopyTo(inked.Slides[0].Id, 300, 400), d => $"{d.Objects(d.Slides[0].Id).Count - count} {Told(d.Objects(d.Slides[0].Id)[^1])}", "1 Ink 'Ink 1' 300,400 200x80");
        Does("and taken away", inked, () => Ink(inked, 2).Delete(), d => (d.Objects(d.Slides[0].Id).Count - count).ToString(), "0");
        Asks("Slides[1].Shapes.Count", count);
        Asks("Slides[1].Shapes[\"Signature\"].Left", 252.28);
        Asks("Slides[1].Shapes[\"Signature\"].AlternativeText", "My name");
        Keep("ink", inked);

        // ---- A package that says of each part of relationships alone what it is, as older LibreOffice writes them: PowerPoint refuses it with one that is not said.
        byte[] singly;
        using (var made = PresentationDocument.New())
        {
            var parts = Entries(made, "").Where(n => n.EndsWith(".rels", StringComparison.Ordinal)).ToList();
            singly = Rewritten(made.ToArray(), "[Content_Types].xml", types => Regex.Replace(types, "<Default Extension=\"rels\"[^>]*/>", "").Replace("</Types>",
                string.Concat(parts.Select(n => $"<Override PartName=\"/{n}\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>")) + "</Types>"));
        }
        foreach (var (name, change) in new (string, Action<PresentationDocument>)[]
        {
            ("slide", d => d.AddSlide(1, "Blank")), ("copy", d => d.DuplicateSlide(d.Slides[0].Id)),
            ("chart", d => d.AddChart(d.Slides[0].Id, FreeSlate.Xlsx.ChartKind.Column, new object?[,] { { null, "a" }, { "b", 1 } })),
        })
        {
            using var alone = PresentationDocument.Open(singly);
            Does($"a {name} where the types are said one by one", alone, () => change(alone),
                d => N(Regex.Matches(Encoding.UTF8.GetString(Entry(d.ToArray(), "[Content_Types].xml")), "Extension=\"rels\"").Count), "1");
            Keep("types-" + name, alone);
        }
    }
}
