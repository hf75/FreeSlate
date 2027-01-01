using System.Globalization;
using FreeSlate;

namespace XlsxCheck.Slides;

// What is said on slides and about them: footers, notes, comments, links, texts found and replaced, the file's properties.
public sealed partial class SlideSteps
{
    void Footers()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(1, deck.Layouts[1].Part);
        string Its(PresentationDocument d) => d.Footers(d.Slides[1]) is var f ? $"{f.Footer ?? "none"} | {f.ShowsNumber} | {f.Date ?? "none"} {f.DateFormat} | {string.Join(", ", d.Objects(d.Slides[1]).Skip(2).Select(Told))}" : "";
        var footers = deck.Footers(slide);
        Is("none at first", "none | False | none  | ", Its(deck));
        Does("a footer", deck, () => footers.Footer = "The foot", Its, "The foot | False | none  | Shape 'Fußzeilenplatzhalter 3' 318,500.5 324x28.75");
        Does("the number", deck, () => footers.ShowsNumber = true, Its, "The foot | True | none  | Shape 'Fußzeilenplatzhalter 3' 318,500.5 324x28.75, Shape 'Foliennummernplatzhalter 4' 678,500.5 216x28.75");
        Does("a date that stays", deck, () => footers.Date = "1 May", d => $"{d.Footers(d.Slides[1]).Date} {d.Footers(d.Slides[1]).DateFormat}", "1 May ");
        Asks("Slides[2].HeadersFooters.Footer.Visible", -1);
        Asks("Slides[2].HeadersFooters.Footer.Text", "The foot");
        Asks("Slides[2].HeadersFooters.SlideNumber.Visible", -1);
        Asks("Slides[2].HeadersFooters.DateAndTime.Visible", -1);
        Asks("Slides[2].HeadersFooters.DateAndTime.UseFormat", 0);
        Asks("Slides[2].HeadersFooters.DateAndTime.Text", "1 May");
        Asks("Slides[2].Shapes[4].TextFrame.TextRange.Text", "2");
        slide = deck.AddSlide(2, deck.Layouts[1].Part);
        footers = deck.Footers(slide);
        Does("the day of the show", deck, () => footers.DateFormat = 4, d => $"{d.Footers(d.Slides[2]).DateFormat} {d.Footers(d.Slides[2]).Date == DateTime.Now.ToString("d. MMMM yyyy", CultureInfo.GetCultureInfo("de-DE"))}", "4 True");
        Asks("Slides[3].HeadersFooters.DateAndTime.UseFormat", -1);
        Asks("Slides[3].HeadersFooters.DateAndTime.Format", 4);
        footers.ShowsNumber = true;
        Does("the number taken away", deck, () => footers.ShowsNumber = false, d => $"{d.Footers(d.Slides[2]).ShowsNumber} {d.Objects(d.Slides[2]).Count}", "False 3");
        Asks("Slides[3].HeadersFooters.SlideNumber.Visible", 0);
        Keep("footers", deck);
        // A layout that has no places for them.
        using var bare = Sheets();
        Refused<InvalidOperationException>("a number on a layout without a place", () => bare.Footers(bare.Slides[0]).ShowsNumber = true);
    }

    /// <summary>A presentation whose layouts have no footers.</summary>
    static PresentationDocument Sheets()
    {
        var file = File.ReadAllBytes(Corpus("text-basic"));
        using var to = new MemoryStream();
        to.Write(file);
        using (var archive = new System.IO.Compression.ZipArchive(to, System.IO.Compression.ZipArchiveMode.Update, true))
        {
            foreach (var entry in archive.Entries.Where(e => e.FullName.StartsWith("ppt/slideLayouts/slideLayout", StringComparison.Ordinal)).ToList())
            {
                string text;
                using (var reader = new StreamReader(entry.Open()))
                    text = reader.ReadToEnd();
                using var writer = new StreamWriter(entry.Open());
                writer.BaseStream.SetLength(0);
                writer.Write(text.Replace("type=\"sldNum\"", "type=\"body\"", StringComparison.Ordinal));
            }
        }
        return PresentationDocument.Open(to.ToArray());
    }

    void Notes()
    {
        using (var deck = PresentationDocument.Open(Corpus("text-basic")))
        {
            Is("no notes", "", deck.Notes(deck.Slides[1]));
            Does("notes where the presentation has none", deck, () => deck.SetNotes(deck.Slides[1], "First\nSecond\vline"), d => d.Notes(d.Slides[1]), "First\nSecond\vline");
            Does("on another slide", deck, () => deck.SetNotes(deck.Slides[2], "Others"), d => d.Notes(d.Slides[1]) + " " + d.Notes(d.Slides[2]), "First\nSecond\vline Others");
            Does("changed", deck, () => deck.SetNotes(deck.Slides[2], "Others again"), d => d.Notes(d.Slides[2]), "Others again");
            Is("one master for both", 1, Entries(deck, "ppt/notesMasters/notesMaster").Count());
            Asks("Slides[2].HasNotesPage", -1);
            Asks("""Slides[2].NotesPage.Shapes.Placeholders[2].TextFrame.TextRange.Text""", "First\rSecond\vline");
            Asks("""Slides[3].NotesPage.Shapes.Placeholders[2].TextFrame.TextRange.Text""", "Others again");
            Asks("Slides[2].NotesPage.Shapes.Count", 3);
            Asks("NotesMaster.Shapes.Count", 6);
            Keep("notes", deck);
            Does("the slide taken away", deck, () => deck.DeleteSlide(deck.Slides[2]), d => $"{d.Slides.Count} {Entries(d, "ppt/notesSlides/notesSlide").Count()}", "4 1");
        }
        using var theirs = PresentationDocument.Open(Corpus("slideshow"));
        var at = theirs.Slides.ToList().FindIndex(s => theirs.Notes(s).Length > 0);
        if (at >= 0)
            Does("notes PowerPoint wrote, changed", theirs, () => theirs.SetNotes(theirs.Slides[at], "Ours"), d => d.Notes(d.Slides[at]), "Ours");
    }

    static string Said(IEnumerable<DeckComment> comments) => string.Join("; ", comments.Select(c =>
        $"{c.Author} ({c.Initials}) '{c.Text.Replace('\n', '/')}'{(c.Left is { } x ? $" at {N(x)},{N(c.Top!.Value)}" : "")}{(c.Done ? " done" : "")}{(c.Shape is { } shape ? $" on {shape}" : "")}{(c.Replies.Count > 0 ? $" [{Said(c.Replies)}]" : "")}"));

    void Comments()
    {
        using (var deck = PresentationDocument.Open(Corpus("text-basic")))
        {
            var slide = deck.Slides[1].Id;
            string Its(PresentationDocument d) => Said(d.Comments(d.Slides[1]));
            var first = "";
            Does("a comment", deck, () => first = deck.AddComment(slide, "What about this?\nSecond line", "Ada Example", left: 30, top: 40), Its, "Ada Example (AE) 'What about this?/Second line' at 30,40");
            var shape = deck.Objects(slide)[0];
            var second = "";
            Does("one on a shape", deck, () => second = deck.AddComment(slide, "A title?", "Bob Beispiel", "BB", 5, 6, shape), Its, "Ada Example (AE) 'What about this?/Second line' at 30,40; Bob Beispiel (BB) 'A title?' at 71,34.75 on 2");
            Does("answers", deck, () => deck.Together(() => { deck.Reply(first, "Yes.", "Bob Beispiel", "BB"); deck.Reply(first, "Good.", "Ada Example"); }), Its, "Ada Example (AE) 'What about this?/Second line' at 30,40 [Bob Beispiel (BB) 'Yes.'; Ada Example (AE) 'Good.']; Bob Beispiel (BB) 'A title?' at 71,34.75 on 2");
            Does("resolved", deck, () => deck.Resolve(second), Its, "Ada Example (AE) 'What about this?/Second line' at 30,40 [Bob Beispiel (BB) 'Yes.'; Ada Example (AE) 'Good.']; Bob Beispiel (BB) 'A title?' at 71,34.75 done on 2");
            Does("one changed", deck, () => deck.SetComment(deck.Comments(slide)[0].Replies[0].Id, "No."), Its, "Ada Example (AE) 'What about this?/Second line' at 30,40 [Bob Beispiel (BB) 'No.'; Ada Example (AE) 'Good.']; Bob Beispiel (BB) 'A title?' at 71,34.75 done on 2");
            Asks("Slides[2].Comments.Count", 2);
            Asks("Slides[2].Comments[1].Author", "Ada Example");
            Asks("Slides[2].Comments[1].AuthorInitials", "AE");
            Asks("Slides[2].Comments[1].Text", "What about this?\rSecond line");
            Asks("Slides[2].Comments[1].Left", 30);
            Asks("Slides[2].Comments[1].Replies.Count", 2);
            Asks("Slides[2].Comments[1].Replies[1].Text", "No.");
            Asks("Slides[2].Comments[1].Replies[1].Author", "Bob Beispiel");
            Asks("Slides[2].Comments[2].Text", "A title?");
            Asks("Slides[2].Comments[2].Left", Math.Round(shape.Left + 5, 2));
            Keep("comments", deck);
            Does("an answer taken away", deck, () => deck.DeleteComment(deck.Comments(slide)[0].Replies[1].Id), Its, "Ada Example (AE) 'What about this?/Second line' at 30,40 [Bob Beispiel (BB) 'No.']; Bob Beispiel (BB) 'A title?' at 71,34.75 done on 2");
            Does("all of them", deck, () => deck.Together(() => { deck.DeleteComment(first); deck.DeleteComment(second); }), d => Its(d) + Entries(d, "ppt/comments").Count(), "0");
        }
        // A presentation with comments of the versions before gets one more of them.
        using var old = PresentationDocument.Open(Corpus("comments"));
        string All(PresentationDocument d) => string.Join(" | ", d.Slides.Select(s => Said(d.Comments(s))));
        Is("what PowerPoint wrote", "Alex Example (AE) 'A slide comment' at 100,50 [Sam Sample (SS) 'A reply']; Sam Sample (SS) 'Second comment' at 700,400 | Chris Classic (CC) 'A classic comment' at 120,150 [Dana Doe (DD) 'A classic reply']; Chris Classic (CC) 'Second classic comment/on two lines' at 600,300 | Alex Example (AE) 'Please check the figures.' at 320,210 on 2 [Sam Sample (SS) 'Done' done]", All(old));
        var classic = old.Slides[1].Id;
        Does("one more", old, () => old.AddComment(classic, "Ours", "Ada Example", left: 10, top: 20), d => Said(d.Comments(d.Slides[1])), "Chris Classic (CC) 'A classic comment' at 120,150 [Dana Doe (DD) 'A classic reply']; Chris Classic (CC) 'Second classic comment/on two lines' at 600,300; Ada Example (AE) 'Ours' at 10,20");
        Does("answered", old, () => old.Reply(old.Comments(classic)[0].Id, "An answer", "Ada Example"), d => Said(d.Comments(d.Slides[1])), "Chris Classic (CC) 'A classic comment' at 120,150 [Dana Doe (DD) 'A classic reply'; Ada Example (AE) 'An answer']; Chris Classic (CC) 'Second classic comment/on two lines' at 600,300; Ada Example (AE) 'Ours' at 10,20");
        Refused<InvalidOperationException>("one of them resolved", () => old.Resolve(old.Comments(classic)[0].Id));
        Asks("Slides[2].Comments.Count", old.Comments(classic).Count);
        Keep("comments-theirs", old);
    }

    static string Link(SlideLink? link, PresentationDocument deck) => link == null ? "none" : $"{link.Kind}{(link.Target != null ? " " + link.Target : "")}{(link.Slide is { } s ? $" {deck.Slides.ToList().FindIndex(x => x.Id == s) + 1}" : "")}{(link.Tip != null ? $" '{link.Tip}'" : "")}{(link.Highlights ? " pressed" : "")}";

    void Links()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(1, deck.Layouts[6].Part);
        SlideLink[] links =
        [
            SlideLink.To("https://example.com/a?b=1#c", "A tip"), SlideLink.ToSlide(deck.Slides[3]), SlideLink.Next, SlideLink.Previous, SlideLink.First, SlideLink.Last, SlideLink.Back, SlideLink.End,
            SlideLink.To("mailto:someone@example.com?subject=Hello"), SlideLink.Next with { Highlights = true }, new SlideLink(SlideLinkKind.Presentation, "other.pptx"),
        ];
        Does("links of shapes", deck, () => deck.Together(() =>
        {
            for (var i = 0; i < links.Length; i++)
                deck.AddShape(slide, "rect", 20 + 80 * i, 20, 70, 40).Link = links[i];
        }), d => string.Join("; ", d.Objects(d.Slides[1]).Select(s => Link(s.Link, d))),
            "Address https://example.com/a?b=1#c 'A tip'; Slide 4; NextSlide; PreviousSlide; FirstSlide; LastSlide; LastSlideViewed; EndShow; Address mailto:someone@example.com?subject=Hello; NextSlide pressed; Presentation other.pptx");
        int[] actions = [7, 7, 1, 2, 3, 4, 5, 6, 7, 1];
        for (var i = 0; i < actions.Length; i++)
            Asks($"Slides[2].Shapes[{i + 1}].ActionSettings[1].Action", actions[i]);
        Asks("Slides[2].Shapes[1].ActionSettings[1].Hyperlink.Address", "https://example.com/a?b=1");
        Asks("Slides[2].Shapes[1].ActionSettings[1].Hyperlink.SubAddress", "c");
        Asks("Slides[2].Shapes[1].ActionSettings[1].Hyperlink.ScreenTip", "A tip");
        Does("one of the pointer moved over", deck, () => deck.Objects(slide)[2].HoverLink = SlideLink.Last, d => Link(d.Objects(d.Slides[1])[2].HoverLink, d) + " " + Link(d.Objects(d.Slides[1])[2].Link, d), "LastSlide NextSlide");
        Asks("Slides[2].Shapes[3].ActionSettings[2].Action", 4);
        Does("one taken away", deck, () => deck.Objects(slide)[3].Link = null, d => Link(d.Objects(d.Slides[1])[3].Link, d), "none");
        actions[3] = 0;
        questions.RemoveAll(q => q.Path == "Slides[2].Shapes[4].ActionSettings[1].Action");
        Asks("Slides[2].Shapes[4].ActionSettings[1].Action", 0);

        // In a text.
        var box = deck.AddTextBox(slide, 20, 100, 400, 30, "Look here for more");
        var paragraph = box.Paragraphs[0];
        string Words(PresentationDocument d) => d.Objects(d.Slides[1])[^1].Paragraphs[0] is var p ? string.Join(' ', new[] { 0, 5, 8, 9, 10 }.Select(o => Link(d.LinkAt(p, o), d))) : "";
        Does("words with a link", deck, () => deck.SetLink(paragraph, 5, 4, SlideLink.To("https://example.com/", "More")), Words, "none Address https://example.com/ 'More' Address https://example.com/ 'More' none none");
        Asks("""Slides[2].Shapes["TextBox 12"].TextFrame.TextRange.Characters(6,4).ActionSettings[1].Hyperlink.Address""", "https://example.com/");
        Asks("""Slides[2].Shapes["TextBox 12"].TextFrame.TextRange.Characters(6,4).ActionSettings[1].Hyperlink.TextToDisplay""", "here");
        Asks("Slides[2].Hyperlinks.Count", 12);
        Keep("links", deck);
        Does("a copy of a shape with two jumps and a pressed one", deck, () => deck.Together(() => { deck.Objects(slide)[2].CopyTo(slide); deck.Objects(slide)[9].CopyTo(deck.Slides[2]); }),
            d => $"{Link(d.Objects(d.Slides[1])[^1].Link, d)} {Link(d.Objects(d.Slides[1])[^1].HoverLink, d)} {Link(d.Objects(d.Slides[2])[^1].Link, d)}", "NextSlide LastSlide NextSlide pressed");
        deck.Undo();
        Does("the words without it", deck, () => deck.SetLink(paragraph, 0, 18, null), Words, "none none none none none");
        Does("the slide of a link taken away", deck, () => deck.DeleteSlide(deck.Slides[3]), d => Link(d.Objects(d.Slides[1])[1].Link, d) + " " + d.Slides.Count, "none 5");
        Refused<InvalidOperationException>("a group with a link", () => deck.Group(slide, deck.Objects(slide)[0], deck.Objects(slide)[1]).Link = SlideLink.Next);
    }

    void Finding()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(1, deck.Layouts[6].Part);
        deck.Together(() =>
        {
            deck.AddTextBox(slide, 20, 20, 400, 30, "Cats and cat, concat Cat.\ncategory");
            var table = deck.AddTable(slide, 1, 2, 20, 200, 400, 30).Table!;
            table[0, 1].Text = "one cat";
            var (a, b) = (deck.AddShape(slide, "rect", 20, 300, 100, 50, "cat a"), deck.AddShape(slide, "rect", 200, 300, 100, 50, "b"));
            deck.Group(slide, a, b);
            deck.SetNotes(slide, "A cat in the notes");
        });
        var box = deck.Objects(slide)[0];
        // Letters of two looks in one word.
        deck.Format(box.Paragraphs[0], 9, 1, new TextFormatting { Bold = true });
        string Found(bool matchCase, bool wholeWords) => string.Join(' ', deck.Find("cat", matchCase, wholeWords).Select(m => $"{(m.Shape is { } s ? s.ToString(CultureInfo.InvariantCulture) : "notes")}{(m.Cell is { } c ? $"({c.Row},{c.Column})" : "")}:{m.Offset}{m.Text}"));
        Is("found", "2:0Cat 2:9cat 2:17cat 2:21Cat 2:0cat 3(0,1):4cat 4:0cat notes:2cat", Found(false, false));
        Is("as it is written", "2:9cat 2:17cat 2:0cat 3(0,1):4cat 4:0cat notes:2cat", Found(true, false));
        Is("as a word", "2:9cat 2:21Cat 3(0,1):4cat 4:0cat notes:2cat", Found(false, true));
        string All(PresentationDocument d) => $"{d.Shape(d.Slides[1], 2)!.Text} | {d.Shape(d.Slides[1], 3)!.Table![0, 1].Text} | {d.Shape(d.Slides[1], 4)!.Text} | {d.Notes(d.Slides[1])}";
        var count = 0;
        Does("replaced as a word", deck, () => count = deck.ReplaceAll("cat", "tiger", wholeWords: true), All, "Cats and tiger, concat tiger.\ncategory | one tiger | tiger a | A tiger in the notes");
        Is("how often", 5, count);
        Is("the first letter's look", "<a:r><a:rPr lang=\"en-US\" b=\"1\"", Says(deck, 1, "b=\"1\"") == "yes" ? "<a:r><a:rPr lang=\"en-US\" b=\"1\"" : "none");
        Asks("Slides[2].Shapes[1].TextFrame.TextRange.Text", "Cats and tiger, concat tiger.\rcategory");
        Asks("Slides[2].Shapes[2].Table.Cell(1,2).Shape.TextFrame.TextRange.Text", "one tiger");
        Keep("finding", deck);
        Does("taken away", deck, () => deck.ReplaceAll("tiger", ""), All, "Cats and , concat .\ncategory | one  |  a | A  in the notes");
        Is("nothing to replace", 0, deck.ReplaceAll("no such text", "x"));
        Does("a font for another", deck, () => deck.Together(() => { deck.Objects(slide)[0].Format(new TextFormatting { Font = "Courier New" }); deck.ReplaceFont("Courier New", "Consolas"); }), d => Says(d, 1, "Courier New") + Says(d, 1, "typeface=\"Consolas\""), "noyes");
    }

    void Properties()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        static string Its(PresentationDocument d) => d.Properties is var p ? $"{p.Title} | {p.Subject} | {p.Keywords} | {p.Comments} | {p.Category} | {p.Status} | {p.Company} | {p.Manager}" : "";
        Does("given", deck, () => deck.SetProperties(new DocumentProperties { Title = "A title", Subject = "About", Keywords = "a, b", Comments = "Said", Category = "Kind", Status = "Draft", Company = "Example", Manager = "Someone" }), Its,
            "A title | About | a, b | Said | Kind | Draft | Example | Someone");
        Does("some taken away", deck, () => deck.SetProperties(new DocumentProperties { Subject = "", Manager = "", Title = "Another" }), Its, "Another |  | a, b | Said | Kind | Draft | Example | ");
        Is("the same again", "False", deck.SetProperties(new DocumentProperties { Title = "Another" }).ToString());
        Asks("""BuiltInDocumentProperties["Title"].Value""", "Another");
        Asks("""BuiltInDocumentProperties["Keywords"].Value""", "a, b");
        Asks("""BuiltInDocumentProperties["Company"].Value""", "Example");
        Keep("properties", deck);
    }
}
