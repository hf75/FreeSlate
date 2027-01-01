using FreeSlate;

namespace XlsxCheck.Slides;

// Texts that become SmartArt, and SmartArt that becomes shapes.
public sealed partial class SlideSteps
{
    static string Members(SlideShape? group) => group is not { Kind: SlideShapeKind.Group } ? "no group" : string.Join(" | ", group.Members.Select(m => $"{m.Name} {m.Preset ?? "free"}{(m.Rotation != 0 ? " turned " + N(m.Rotation) : "")}{(string.IsNullOrEmpty(m.Text) ? "" : " '" + m.Text.Replace('\n', '/') + "'")}"));

    void Conversions()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(1, deck.Layouts[6].Part);
        SlideShape Its(PresentationDocument d, int number, int index = 0) => d.Objects(d.Slides[number])[index];

        // What stays of a text: its points and levels, bold, italic, underlined, raised letters, links to the web.
        deck.AddShape(slide, "rect", 20, 20, 60, 60);
        var box = deck.AddTextBox(slide, 40, 120, 600, 300, "Big red link\n\nDeep\nLast\vline");
        deck.AddShape(slide, "ellipse", 860, 440, 60, 60);
        var paragraphs = box.Paragraphs;
        deck.Together(() =>
        {
            deck.Format(paragraphs[0], 0, 3, new TextFormatting { Bold = true, Size = 40 });
            deck.Format(paragraphs[0], 4, 3, new TextFormatting { Italic = true, Color = "C00000" });
            deck.SetLink(paragraphs[0], 8, 4, SlideLink.To("https://example.com/"));
            deck.Format(paragraphs[2], new ParagraphFormatting { ListLevel = 2 });
            box.Description = "of the text";
            box.AddEffect(SlideEffectKind.Fade);
        });
        string One(PresentationDocument d) => $"{string.Join(", ", d.Objects(d.Slides[1]).Select(o => o.Name))}: {Told(Its(d, 1, 1))} {Drawn(Its(d, 1, 1))} effects {d.Effects(d.Slides[1]).Count} '{Its(d, 1, 1).Description}'";
        Does("a text made a diagram", deck, () => box.ConvertToSmartArt("process1"), One,
            "Rectangle 1, Diagram 4, Oval 3: SmartArt 'Diagram 4' 40,120 600x142.98 process1 accent1_2 simple1 Big red link/>Deep/Last line effects 0 ''");
        Asks("Slides[2].Shapes[2].HasSmartArt", -1);
        Asks("Slides[2].Shapes[2].SmartArt.AllNodes.Count", 3);
        Asks("Slides[2].Shapes[2].SmartArt.AllNodes(1).TextFrame2.TextRange.Characters(1,3).Font.Bold", -1);
        Asks("Slides[2].Shapes[2].SmartArt.AllNodes(1).TextFrame2.TextRange.Characters(5,3).Font.Italic", -1);
        Asks("Slides[2].Shapes[2].SmartArt.AllNodes(2).Level", 2);
        Asks("Slides[2].TimeLine.MainSequence.Count", 0);
        Refused<InvalidOperationException>("a shape without words", () => deck.Objects(slide)[0].ConvertToSmartArt("process1"));
        Refused<ArgumentException>("a layout there is none of", () => deck.Objects(deck.Slides[0])[0].ConvertToSmartArt("nothing of the kind"));

        // A placeholder is gone afterwards.
        slide = deck.AddSlide(2, deck.Layouts[1].Part);
        deck.Objects(slide)[0].Text = "Title";
        deck.Objects(slide)[1].Text = "One\nTwo";
        var place = Place(deck.Objects(slide)[1]);
        Does("a placeholder's text made a diagram", deck, () => deck.Objects(slide)[1].ConvertToSmartArt("hList1"), d => $"{Told(Its(d, 2, 1))} {Drawn(Its(d, 2, 1))} {Its(d, 2, 1).Placeholder?.ToString() ?? "no place"}", $"SmartArt 'Diagram 3' {place} hList1 accent1_2 simple1 One/Two no place");

        // Shapes of a diagram.
        slide = deck.AddSlide(3, deck.Layouts[6].Part);
        deck.AddShape(slide, "rect", 20, 20, 60, 60);
        var art = deck.AddSmartArt(slide, "process1", "Plan\nBuild\nShip", 100, 100, 700, 300);
        deck.AddShape(slide, "ellipse", 860, 440, 60, 60);
        deck.Together(() =>
        {
            art.Description = "three steps";
            art.AddEffect(SlideEffectKind.Wipe);
        });
        string Three(PresentationDocument d) => $"{string.Join(", ", d.Objects(d.Slides[3]).Where(o => o.Parent == null).Select(o => o.Name))}: {Members(Its(d, 3, 1))} '{Its(d, 3, 1).Description}' effects {d.Effects(d.Slides[3]).Count} parts {Entries(d, "ppt/diagrams/").Count()}";
        Does("a diagram made shapes", deck, () => art.ConvertToShapes(), Three,
            "Rectangle 1, Group 4, Oval 3: Rectangle: Diagonal Corners Rounded 5 round2DiagRect 'Plan' | Arrow: Right 6 rightArrow | Rectangle: Diagonal Corners Rounded 7 round2DiagRect 'Build' | Arrow: Right 8 rightArrow | Rectangle: Diagonal Corners Rounded 9 round2DiagRect 'Ship' 'three steps' effects 0 parts 12");
        Asks("Slides[4].Shapes[2].Type", 6);
        Asks("Slides[4].Shapes[2].GroupItems.Count", 5);
        Asks("Slides[4].Shapes[2].GroupItems(1).TextFrame.TextRange.Text", "Plan");
        Refused<InvalidOperationException>("what is no diagram", () => deck.Objects(slide)[0].ConvertToShapes());

        // Texts that stand upright in shapes that are turned.
        foreach (var (layout, at, wanted) in new[]
        {
            ("chevron2", 4, "Rectangle: Rounded Corners 3 roundRect 'Page' | Freeform: Shape 4 free 'Book' | Rectangle: Rounded Corners 5 roundRect | Freeform: Shape 6 free 'Board' | Rectangle: Rounded Corners 7 roundRect | Freeform: Shape 8 free 'Sail'"),
            ("arrow1", 5, "Arrow: Up 3 upArrow 'Book/Page' | Freeform: Shape 4 free turned 30 'Board' | Freeform: Shape 5 free turned 330 'Sail'"),
            ("pyramid3", 6, "Freeform: Shape 3 free 'Page' | Freeform: Shape 4 free 'Book' | Freeform: Shape 5 free 'Board' | Freeform: Shape 6 free 'Sail'"),
            ("cycle4", 7, "Freeform: Shape 3 free 'Page' | Freeform: Shape 4 free 'Book' | Rectangle: Single Corner Rounded 5 round1Rect 'Board' | Freeform: Shape 6 free 'Sail' | Rectangle: Single Corner Rounded 7 round1Rect turned 180 | Oval 8 ellipse | Arrow: Circular 9 circularArrow | Arrow: Circular 10 circularArrow"),
            ("hList2", 8, "Rectangle: Single Corner Rounded 3 round1Rect 'Page' | Rectangle 4 rect turned 270 'Book' | Rectangle: Diagonal Corners Rounded 5 round2DiagRect | Rectangle: Single Corner Rounded 6 round1Rect | Rectangle 7 rect turned 270 'Board' | Rectangle: Diagonal Corners Rounded 8 round2DiagRect | Rectangle: Single Corner Rounded 9 round1Rect | Rectangle 10 rect turned 270 'Sail' | Rectangle: Diagonal Corners Rounded 11 round2DiagRect"),
            ("radial1", 9, "Oval 3 ellipse 'Book' | Freeform: Shape 4 free turned 270 | Oval 5 ellipse 'Page'"),
        })
        {
            slide = deck.AddSlide(at, deck.Layouts[6].Part);
            var turned = deck.AddSmartArt(slide, layout, "Book\n\tPage\nBoard\nSail", 60, 40, 800, 440);
            Does("shapes of " + layout, deck, () => turned.ConvertToShapes(), d => Members(Its(d, at)), wanted);
            if (at > 4)
                Asks($"Slides[{at + 1}].Shapes[1].Type", 6);
        }

        // Alone they are shapes like others.
        Does("one of them by itself", deck, () => deck.Together(() => deck.Objects(deck.Slides[4])[0].Ungroup()[0].Text = "Taken out"), d => Its(d, 4).Text ?? "", "Taken out");
        Keep("conversions", deck);
    }
}
