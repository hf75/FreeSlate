using System.Globalization;
using FreeSlate;
using FreeSlate.Skia;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Slides;

// Slides of one presentation put into another, as "Reuse Slides" does.
sealed partial class SlideSteps
{
    /// <summary>A presentation in which slides have most of what goes with them: notes, comments, links among them, a background, a transition, an effect, a table, a picture.</summary>
    static PresentationDocument Harbour(double width = 960, double height = 540)
    {
        var deck = PresentationDocument.New(width, height);
        var cover = deck.Slides[0].Id;
        deck.Placeholder(cover, PlaceholderKind.CenteredTitle)!.Text = "The harbour";
        var ships = deck.AddSlide(1, "Title and Content");
        deck.Placeholder(ships, PlaceholderKind.Title)!.Text = "Ships";
        deck.Placeholder(ships, PlaceholderKind.Content)!.Text = "Ferries\nFreight";
        deck.SetNotes(ships, "Say hello");
        var plan = deck.AddSlide(2, "Title Only");
        deck.Placeholder(plan, PlaceholderKind.Title)!.Text = "Plan";
        deck.Background(plan).Fill = StyleColor.FromRgb(0xDDEEFF);
        var quay = deck.AddShape(plan, "roundRect", width / 8, height / 2, 150, 60, "Quay");
        deck.AddTable(plan, 2, 2, width / 2, height / 3, 200).Table![0, 0].Text = "Pier";
        deck.AddPicture(plan, Small, 20, 20, 60, 60);
        var last = deck.AddSlide(3, "Blank");
        var back = deck.AddTextBox(last, 40, 40, 300, 40, "Back");
        quay.Link = SlideLink.ToSlide(last);
        back.Link = SlideLink.ToSlide(cover);
        deck.SetTransition(plan, new SlideTransition(SlideTransitionKind.Push) { Seconds = 1.5 });
        quay.AddEffect(SlideEffectKind.Fade);
        deck.Reply(deck.AddComment(ships, "Which ones?", "Ann Other", left: 30, top: 20), "All of them", "Ben Else");
        deck.HideSlide(last);
        return deck;
    }

    /// <summary>What goes with slides, a line for each.</summary>
    static string Brought(PresentationDocument d, int first, int count) => string.Join("; ", d.Slides.Skip(first).Take(count).Select(s =>
    {
        var texts = string.Join('/', d.Objects(s).Where(h => h.Text is { Length: > 0 }).Select(h => h.Text!.Replace('\n', ' ')));
        var comments = string.Join('/', d.Comments(s).Select(c => $"{c.Author}: {c.Text} ({string.Join(' ', c.Replies.Select(r => $"{r.Author}: {r.Text}"))})"));
        var links = string.Join('/', d.Objects(s).Where(h => h.Link?.Slide != null).Select(h => "to " + (d.Slides.ToList().FindIndex(x => x.Id == h.Link!.Slide) + 1).ToString(CultureInfo.InvariantCulture)));
        return string.Join(' ', new[] { d.LayoutOf(s).Name, texts, d.Notes(s), comments, d.Transition(s).Kind is SlideTransitionKind.None ? "" : d.Transition(s).Kind.ToString(), d.Effects(s).Count > 0 ? "effects " + d.Effects(s).Count.ToString(CultureInfo.InvariantCulture) : "", links,
            d.HasBackground(s) ? "own background" : "", s.Hidden ? "hidden" : "" }.Where(t => t.Length > 0));
    }));

    void Inserting()
    {
        var from = Harbour();
        uint[] there = [.. from.Slides.Select(s => s.Id)];
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var before = from.ToArray();
        // In the design of the slide before, with a layout of the same kind; a link leads to the copy or goes.
        Does("slides of another presentation", deck, () => deck.InsertSlides(1, from, [there[0], there[2], there[1]]), d => $"{d.Slides.Count} {d.Layouts.Count} {Brought(d, 1, 3)}",
            "8 12 Titelfolie The harbour; Nur Titel Plan/Quay Push effects 1; Titel und Inhalt Ships/Ferries Freight Say hello Ann Other: Which ones? (Ben Else: All of them)");
        Is("the other presentation stays as it was", "", Other(before, from.ToArray()));
        // With their own design, which comes once.
        Does("slides with their own design", deck, () => deck.InsertSlides(8, from, keepsDesign: true), d => $"{d.Slides.Count} {d.Layouts.Count} {Brought(d, 8, 4)}",
            "12 21 Title Slide The harbour; Title and Content Ships/Ferries Freight Say hello Ann Other: Which ones? (Ben Else: All of them); Title Only Plan/Quay Push effects 1 to 12 own background; Blank Back to 9 hidden");
        Does("more slides of that design", deck, () => deck.InsertSlides(12, from, [there[3]], keepsDesign: true), d => $"{d.Slides.Count} {d.Layouts.Count} {Brought(d, 12, 1)}", "13 21 Blank Back hidden");
        Does("slides after one of that design", deck, () => deck.InsertSlides(13, from, [there[1]]), d => $"{d.Slides.Count} {d.Layouts.Count} {Brought(d, 13, 1)}", "14 21 Title and Content Ships/Ferries Freight Say hello Ann Other: Which ones? (Ben Else: All of them)");
        // A layout that is missing here comes along, once.
        using var theirs = PresentationDocument.Open(Corpus("text-basic"));
        Does("a layout that is missing", deck, () => deck.InsertSlides(14, theirs, [theirs.Slides[1].Id, theirs.Slides[4].Id]), d => $"{d.Slides.Count} {d.Layouts.Count} {string.Join('/', d.Slides.Skip(14).Select(s => d.LayoutOf(s).Name))}", "16 22 Titel und Text/Titel und Text");
        // Copies within a presentation.
        Does("slides of its own", deck, () => deck.InsertSlides(0, deck, [deck.Slides[8].Id, deck.Slides[11].Id]), d => $"{d.Slides.Count} {d.Layouts.Count} {Brought(d, 0, 2)}", "18 22 Title Slide The harbour; Blank Back to 1 hidden");
        for (var i = 0; i < deck.Slides.Count; i++)
        {
            Asks($"Slides[{i + 1}].CustomLayout.Name", deck.LayoutOf(deck.Slides[i]).Name);
            Asks($"Slides[{i + 1}].SlideID", deck.Slides[i].Id);
            Asks($"Slides[{i + 1}].Shapes.Count", deck.Objects(deck.Slides[i]).Count);
            Asks($"Slides[{i + 1}].SlideShowTransition.Hidden", deck.Slides[i].Hidden ? -1 : 0);
            Asks($"Slides[{i + 1}].Comments.Count", deck.Comments(deck.Slides[i]).Count);
            Asks($"Slides[{i + 1}].TimeLine.MainSequence.Count", deck.Effects(deck.Slides[i]).Count);
        }
        Asks("Designs.Count", 2);
        Asks("Designs[1].SlideMaster.CustomLayouts.Count", 12);
        Asks("Designs[2].SlideMaster.CustomLayouts.Count", 10);
        Asks("Slides[6].NotesPage.Shapes.Placeholders[2].TextFrame.TextRange.Text", "Say hello");
        Asks("Slides[6].Comments[1].Author", "Ann Other");
        Asks("Slides[6].Comments[1].Text", "Which ones?");
        Asks("Slides[13].Shapes[2].ActionSettings[1].Hyperlink.SubAddress", $"{deck.Slides[13].Id},14, ");
        Keep("insert", deck);

        // Of another size they are fitted.
        using var small = PresentationDocument.Open(Corpus("text-basic"));
        small.SetSlideSize(720, 540);
        Does("slides of another size", small, () => small.InsertSlides(0, from, [there[2]]), d => $"{Place(d.Objects(d.Slides[0])[1])} {d.SlideSize.Width:0}", "90,270 112.5x45 720");
        Does("the same with their design", small, () => small.InsertSlides(0, from, [there[0], there[2]], keepsDesign: true), d => $"{Place(d.Objects(d.Slides[1])[1])} {d.Layouts.Count}", "90,270 112.5x45 21");
        Is("the presentation of another size stays as it was", "", Other(before, from.ToArray()));
        Keep("insert-small", small);

        // Into the comments of the versions before PowerPoint 365, sections, and a presentation of another kind of comments.
        using var old = PresentationDocument.Open(Corpus("comments"));
        old.AddSection("First", old.Slides[0].Id);
        old.AddSection("Second", old.Slides[1].Id);
        string Told(PresentationDocument d) => $"{Brought(d, 1, 1)} {string.Join(' ', d.Sections.Select(s => $"{s.Name} {s.Slides.Count}"))}";
        var sized = (old.SlideSize, from.SlideSize);
        Is("both of one size", true, sized.Item1 == sized.Item2);
        Does("comments of another kind", old, () => old.InsertSlides(1, from, [there[1]]), Told, $"Titel und Inhalt Ships/Ferries Freight Say hello Ann Other: Which ones? (Ben Else: All of them) First 2 Second {old.Slides.Count - 1}");
        Asks("Slides[2].Comments[1].Text", "Which ones?");
        Asks("Slides[2].Comments[1].Author", "Ann Other");
        Keep("insert-old", old);
        // Of OpenDocument, and into it.
        using var foreign = PresentationDocument.Open(from.ToArray(PresentationFormat.OpenDocument));
        static string Texts(PresentationDocument d, int first, int count) => string.Join("; ", d.Slides.Skip(first).Take(count).Select(s => string.Join('/', d.Objects(s).Where(h => h.Text is { Length: > 0 }).Select(h => h.Text!.Replace('\n', ' ')))));
        using var mixed = PresentationDocument.Open(Corpus("text-basic"));
        Does("slides of OpenDocument", mixed, () => mixed.InsertSlides(1, foreign, keepsDesign: true), d => $"{d.Slides.Count} {Texts(d, 1, 4)}", "9 The harbour; Ships/Ferries Freight; Plan/Quay; Back");
        // The notes of such files stand in places PowerPoint knows, under the picture of the slide.
        Asks("Slides[3].NotesPage.Shapes.Placeholders[2].TextFrame.TextRange.Text", "Say hello");
        Asks("Slides[3].NotesPage.Shapes.Placeholders[2].PlaceholderFormat.Type", 2);
        Asks("Slides[3].NotesPage.Shapes.Placeholders[2].Top", 333.0);
        Keep("insert-odp", mixed);
        foreign.InsertSlides(1, theirs, [theirs.Slides[0].Id]);
        using var saved = PresentationDocument.Open(foreign.ToArray(PresentationFormat.OpenDocument));
        Is("slides put into OpenDocument", $"5 {Texts(theirs, 0, 1)}; Ships/Ferries Freight", $"{saved.Slides.Count} {Texts(saved, 1, 2)}");
        Refused<ArgumentOutOfRangeException>("a place beyond the last", () => old.InsertSlides(99, from));
        Refused<ArgumentException>("a slide there is none of", () => old.InsertSlides(0, from, [4711]));
        Is("no slides", 0, old.InsertSlides(0, from, []).Count);
    }

    /// <summary>Every slide of the corpus keeps its picture in another presentation, where it is put with its design.</summary>
    void InsertingAll()
    {
        var all = PresentationDocument.Open(Corpus("text-basic"));
        foreach (var path in Directory.GetFiles(Path.GetDirectoryName(Corpus("x"))!, "*.pptx").Where(p => !p.Contains("encrypted", StringComparison.Ordinal)).Order(StringComparer.Ordinal))
        {
            var name = Path.GetFileNameWithoutExtension(path);
            using var theirs = PresentationDocument.Open(path);
            using var into = PresentationDocument.Open(Corpus("text-basic"));
            var had = into.ToArray();
            // In front, where they have the numbers they had.
            into.InsertSlides(0, theirs, keepsDesign: true);
            using var again = PresentationDocument.Open(into.ToArray());
            Is($"slides of {name} that look otherwise", "", string.Join(' ', Enumerable.Range(0, theirs.Slides.Count).Where(i => !Picture(theirs, i).AsSpan().SequenceEqual(Picture(again, i))).Select(i => i + 1)));
            into.Undo();
            Is($"slides of {name}: undone", "", Other(had, into.ToArray()));
            if (name is "animations-gallery" or "charts" or "comments" or "media" or "models" or "objects" or "smartart" or "slideshow" or "tables-more" or "transitions-2013")
                all.InsertSlides(all.Slides.Count, theirs, [.. theirs.Slides.Take(3).Select(s => s.Id)], keepsDesign: name.Length % 2 == 0);
        }
        Asks("Slides.Count", all.Slides.Count);
        Keep("insert-all", all);
    }

    static byte[] Picture(PresentationDocument deck, int slide)
    {
        var scene = deck.Scene(slide);
        return SkiaScene.Png(scene, 0.5, (int)Math.Ceiling(scene.Width * 2 / 3), (int)Math.Ceiling(scene.Height * 2 / 3));
    }
}
