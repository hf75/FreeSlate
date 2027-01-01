using FreeSlate;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Slides;

// Slides as a whole: hidden, their layouts and backgrounds, sections, the size of all.
public sealed partial class SlideSteps
{
    /// <summary>What is on a slide with its texts, from the lowest to the uppermost.</summary>
    static string Laid(PresentationDocument deck, int slide) => string.Join("; ", deck.Objects(deck.Slides[slide]).Select(s => $"{s.Name} {Place(s)}" + (s.Text is { Length: > 0 } ? $" '{s.Text.Replace('\n', '/')}'" : "")));

    /// <summary>Whether a slide's XML holds a piece of text.</summary>
    static string Says(PresentationDocument deck, int slide, string piece) => System.Text.Encoding.UTF8.GetString(Bytes(deck, deck.PartOf(deck.Slides[slide])[1..])).Contains(piece, StringComparison.Ordinal) ? "yes" : "no";

    /// <summary>Gives every placeholder of a slide a text: "text 1", "text 2" …</summary>
    static void Worded(PresentationDocument deck, uint slide) => deck.Together(() =>
    {
        var number = 0;
        foreach (var shape in deck.Objects(slide))
            shape.Text = $"text {++number}";
    });

    void Pages()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        string Layout(int index) => deck.Layouts[index].Part;
        Is("the layout of a slide", deck.Layouts[deck.Layouts.ToList().FindIndex(l => l.Part == deck.LayoutOf(deck.Slides[1]).Part)].Name, deck.LayoutOf(deck.Slides[1]).Name);

        Does("a slide hidden", deck, () => deck.HideSlide(deck.Slides[2]), d => string.Join(' ', d.Slides.Select(s => s.Hidden)), "False False True False False");
        Does("and one shown again", deck, () => deck.Together(() => { deck.HideSlide(deck.Slides[3]); deck.HideSlide(deck.Slides[2], false); }), d => string.Join(' ', d.Slides.Select(s => s.Hidden)), "False False False True False");
        // (Eleven slides come before it.)
        Asks("Slides[14].SlideShowTransition.Hidden", 0);
        Asks("Slides[15].SlideShowTransition.Hidden", -1);

        // Layouts: what PowerPoint made of the same slides (measured), title and content first.
        uint Fresh(int at, int layout, bool worded = true)
        {
            var slide = deck.AddSlide(at, Layout(layout));
            if (worded)
                Worded(deck, slide);
            return slide;
        }
        const string Title = "Titel 1 66,28.75 828x104.38 'text 1'";
        var slide = Fresh(1, 1);
        Is("title and content", Title + "; Inhaltsplatzhalter 2 66,143.75 828x342.63 'text 2'", Laid(deck, 1));
        Does("to two contents", deck, () => deck.SetLayout(slide, Layout(3)), d => Laid(d, 1), Title + "; Inhaltsplatzhalter 2 66,143.75 408x342.63 'text 2'; Inhaltsplatzhalter 3 486,143.75 408x342.63");
        Is("its layout now", "Zwei Inhalte", deck.LayoutOf(slide).Name);
        Does("to the title alone", deck, () => deck.SetLayout(slide, Layout(5)), d => Laid(d, 1), Title + "; Inhaltsplatzhalter 2 0,143.75 408x342.63 'text 2'");
        Asks("Slides[2].CustomLayout.Name", "Nur Titel");
        Asks("Slides[2].Shapes.Count", 2);
        Asks("Slides[2].Shapes[2].Left", 0);
        Asks("Slides[2].Shapes[2].PlaceholderFormat.Type", 7);
        slide = Fresh(2, 1);
        Does("to the blank one", deck, () => deck.SetLayout(slide, Layout(6)), d => Laid(d, 2), "Titel 1 0,28.75 828x104.38 'text 1'; Inhaltsplatzhalter 2 0,143.75 828x342.63 'text 2'");
        slide = Fresh(3, 1);
        Does("to the title slide", deck, () => deck.SetLayout(slide, Layout(0)), d => Laid(d, 3), "Titel 1 120,88.38 720x188 'text 1'; Inhaltsplatzhalter 2 120,283.63 720x130.37 'text 2'");
        Asks("Slides[4].Shapes[1].PlaceholderFormat.Type", 3);
        Asks("Slides[4].Shapes[2].PlaceholderFormat.Type", 4);
        Asks("Slides[4].Shapes[2].TextFrame.TextRange.Font.Size", 24);
        slide = Fresh(4, 3);
        Does("two contents to one", deck, () => deck.SetLayout(slide, Layout(1)), d => Laid(d, 4), Title + "; Inhaltsplatzhalter 2 66,143.75 828x342.63 'text 2'; Inhaltsplatzhalter 3 552,143.75 408x342.63 'text 3'");
        slide = Fresh(5, 4);
        Does("a comparison to one content", deck, () => deck.SetLayout(slide, Layout(1)), d => Laid(d, 5),
            Title + "; Inhaltsplatzhalter 3 66,143.75 828x342.63 'text 3'; Textplatzhalter 2 0,132.38 406.12x64.87 'text 2'; Textplatzhalter 4 551.87,132.38 408.13x64.87 'text 4'; Inhaltsplatzhalter 5 551.87,197.25 408.13x290.13 'text 5'");
        slide = Fresh(6, 1);
        Does("to a picture with a caption", deck, () => deck.SetLayout(slide, Layout(8)), d => Laid(d, 6),
            "Titel 1 66.13,36 309.62x126 'text 1'; Bildplatzhalter 3 408.13,77.75 486x383.75; Inhaltsplatzhalter 2 66.13,162 309.62x300.13 'text 2'");
        Asks("Slides[7].Shapes[2].PlaceholderFormat.Type", 18);
        Asks("Slides[7].Shapes[3].TextFrame.TextRange.Font.Size", 16);
        slide = Fresh(7, 6, false);
        Does("a blank one to two contents", deck, () => deck.SetLayout(slide, Layout(3)), d => Laid(d, 7), "Titel 1 66,28.75 828x104.38; Inhaltsplatzhalter 2 66,143.75 408x342.63; Inhaltsplatzhalter 3 486,143.75 408x342.63");
        Does("and back", deck, () => deck.SetLayout(slide, Layout(6)), d => Laid(d, 7), "");
        Asks("Slides[8].Shapes.Count", 0);
        Refused<ArgumentException>("a layout the presentation has not", () => deck.SetLayout(slide, "/ppt/slideLayouts/none.xml"));

        // Other shapes keep their places among what is drawn, the placeholders gather at the lowest.
        slide = Fresh(8, 4);
        deck.Together(() =>
        {
            deck.AddShape(slide, "rect", 10, 10, 20, 20).Name = "over";
            var between = deck.AddShape(slide, "rect", 40, 10, 20, 20);
            between.Name = "between";
            for (var i = 0; i < 4; i++)
                between.SendBackward();
            var under = deck.AddShape(slide, "rect", 70, 10, 20, 20);
            under.Name = "under";
            under.SendToBack();
        });
        Does("a comparison to two contents, shapes between", deck, () => deck.SetLayout(slide, Layout(3)), d => Tree(d.Objects(d.Slides[8])), "under, Titel 1, Inhaltsplatzhalter 3, Inhaltsplatzhalter 5, Textplatzhalter 2, Textplatzhalter 4, between, over");

        // A picture in a place for anything, then in one for pictures, a table likewise.
        slide = Fresh(9, 1, false);
        deck.Objects(slide)[1].SetPicture(Fields(300, 200));
        Is("a picture in the content", "367.5,240.06 225x150", Place(deck.Objects(slide)[1]));
        Does("into the picture's place", deck, () => deck.SetLayout(slide, Layout(8)), d => Laid(d, 9) + " " + d.Objects(d.Slides[9])[1].Crop, "Titel 1 66.13,36 309.62x126; Inhaltsplatzhalter 2 408.13,77.75 486x383.75; Textplatzhalter 3 66.13,162 309.62x300.13 " + new PictureCrop(0.07785, 0, 0.07785, 0));
        Does("and out of it", deck, () => deck.SetLayout(slide, Layout(1)), d => Laid(d, 9), "Titel 1 66,28.75 828x104.38; Inhaltsplatzhalter 2 367.5,240.06 225x150");
        Asks("Slides[10].Shapes[2].Width", 225);
        Asks("Slides[10].Shapes[2].PlaceholderFormat.ContainedType", 13);
        Asks("Slides[10].Shapes[2].PictureFormat.CropLeft", 0);
        slide = Fresh(10, 1, false);
        deck.Objects(slide)[1].SetTable(2, 3);
        Does("a table to two contents", deck, () => deck.SetLayout(slide, Layout(3)), d => Laid(d, 10) + " " + N(d.Objects(d.Slides[10])[1].Table![0, 0].Margins.Left), "Titel 1 66,28.75 828x104.38; Inhaltsplatzhalter 2 66,143.75 408x58.4; Inhaltsplatzhalter 3 486,143.75 408x342.63 3.55");
        Asks("Slides[11].Shapes[2].Width", 408);
        Asks("Slides[11].Shapes[2].Height", 58.4);

        // Reset: places and letters go back, fills and margins stay, a title taken away comes back.
        slide = Fresh(11, 1);
        deck.Together(() =>
        {
            var (title, body) = (deck.Objects(slide)[0], deck.Objects(slide)[1]);
            body.Text = "one\ntwo";
            body.Place(100, 200, 300, 200);
            body.Rotation = 10;
            body.Format(new TextFormatting { Bold = true, Color = "FF0000" });
            body.Look.Fill = StyleColor.FromRgb(0xFFFF00);
            title.Delete();
        });
        Does("reset", deck, () => deck.ResetSlide(slide), d => Laid(d, 11) + " " + Says(d, 11, " b=\"1\"") + " " + Color(d.Objects(d.Slides[11])[1].Look.Fill), "Titel 3 66,28.75 828x104.38; Inhaltsplatzhalter 2 66,143.75 828x342.63 'one/two' no FFFF00");
        Asks("Slides[12].Shapes[1].PlaceholderFormat.Type", 1);
        Asks("Slides[12].Shapes[2].TextFrame.TextRange.Font.Bold", 0);
        Asks("Slides[12].Shapes[2].Fill.ForeColor.RGB", 0x00FFFF);
        Keep("pages", deck);
    }

    void Backgrounds()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.Slides[1].Id;
        string Its(PresentationDocument d) => $"{d.HasBackground(d.Slides[1])} {Color(d.Background(d.Slides[1]).Fill)} {d.ShowsMasterObjects(d.Slides[1])}";
        Does("a colour", deck, () => deck.Background(slide).Fill = StyleColor.FromRgb(0x204060), Its, "True 204060 True");
        Does("one of the theme", deck, () => deck.Background(slide).Fill = StyleColor.FromTheme(4, 0.8), Its, "True theme 4 0.8 True");
        Does("none of its own", deck, () => deck.Background(slide).Fill = null, Its, "False none True");
        Does("without the master's objects", deck, () => deck.ShowMasterObjects(slide, false), Its, "False none False");
        Keep("backgrounds", deck);
    }

    void SectionsAndSizes()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        string Its(PresentationDocument d) => string.Join("; ", d.Sections.Select(s => $"{s.Name} {string.Join(',', s.Slides.Select(i => d.Slides.ToList().FindIndex(x => x.Id == i) + 1))}"));
        Is("no sections", "", Its(deck));
        Does("a section from the third slide", deck, () => deck.AddSection("Middle", deck.Slides[2]), Its, "Default Section 1,2; Middle 3,4,5");
        Does("another from the fifth", deck, () => deck.AddSection("End", deck.Slides[4]), Its, "Default Section 1,2; Middle 3,4; End 5");
        Does("an empty one at the end", deck, () => deck.AddSection("Empty"), Its, "Default Section 1,2; Middle 3,4; End 5; Empty ");
        Does("renamed", deck, () => deck.RenameSection(deck.Sections[0].Id, "Start"), Its, "Start 1,2; Middle 3,4; End 5; Empty ");
        Does("moved to the front", deck, () => deck.MoveSection(deck.Sections[2].Id, 0), Its, "End 1; Start 2,3; Middle 4,5; Empty ");
        Does("one taken away, its slides to the one before", deck, () => deck.DeleteSection(deck.Sections[1].Id), Its, "End 1,2,3; Middle 4,5; Empty ");
        Refused<InvalidOperationException>("the first of several without its slides", () => deck.DeleteSection(deck.Sections[0].Id));
        Asks("SectionProperties.Count", 3);
        Asks("SectionProperties.Name(1)", "End");
        Asks("SectionProperties.SlidesCount(1)", 3);
        Asks("SectionProperties.FirstSlide(2)", 4);
        Asks("SectionProperties.SlidesCount(3)", 0);
        Keep("sections", deck);
        Does("one with its slides", deck, () => deck.DeleteSection(deck.Sections[0].Id, withSlides: true), d => Its(d) + $" of {d.Slides.Count}", "Middle 1,2; Empty  of 2");
        deck.DeleteSection(deck.Sections[1].Id);
        Does("the last", deck, () => deck.DeleteSection(deck.Sections[0].Id), d => Its(d) + $" of {d.Slides.Count}", " of 2");
    }

    /// <summary>The presentation whose slides get another size, as PowerPoint was given it to measure what it does.</summary>
    static PresentationDocument Sized()
    {
        var deck = PresentationDocument.Open(Corpus("text-basic"));
        while (deck.Slides.Count > 1)
            deck.DeleteSlide(deck.Slides[1]);
        var slide = deck.AddSlide(0, deck.Layouts[1].Part);
        deck.DeleteSlide(deck.Slides[1]);
        deck.Together(() =>
        {
            var (title, body) = (deck.Objects(slide)[0], deck.Objects(slide)[1]);
            title.Text = "Title";
            title.Format(new TextFormatting { Size = 30 });
            title.Place(200, 28.75, 400, 104.375);
            body.Text = "Body\nMore";
            deck.AddTextBox(slide, 40, 460, 300, 53, "one\ntwo").Format(new TextFormatting { Size = 20 });
            deck.AddConnector(slide, ConnectorKind.Straight, 100, 100, 300, 200);
            deck.AddFreeform(slide, "M 450 100 L 600 100 L 525 220 Z");
            var shape = deck.AddShape(slide, "rect", 650, 300, 200, 100);
            shape.Text = "with own margins";
            shape.Room!.Margins = (20, 10, 5, 0);
            var table = deck.AddTable(slide, 2, 2, 500, 200, 300, 60).Table!;
            table[0, 0].Text = "a";
        });
        return deck;
    }

    void Sizes()
    {
        string Its(PresentationDocument d) => $"{N(d.SlideSize.Width)}x{N(d.SlideSize.Height)} | {Laid(d, 0)}";
        (string Name, double Width, double Height, string Wanted)[] all =
        [
            ("four", 720, 540, "720x540 | Titel 1 150,89.06 300x78.28 'Title'; Inhaltsplatzhalter 2 49.5,143.75 621x342.63 'Body/More'; TextBox 3 30,412.5 225x43.62 'one/two'; Straight Arrow Connector 4 75,142.5 150x75; Freeform: Shape 5 337.5,142.5 112.5x90; Rectangle 6 487.5,292.5 150x75 'with own margins'; Table 7 375,217.5 225x45"),
            ("large", 1200, 540, "1200x540 | Titel 1 320,28.75 400x104.37 'Title'; Inhaltsplatzhalter 2 82.5,143.75 1035x342.63 'Body/More'; TextBox 3 160,460 300x55.74 'one/two'; Straight Arrow Connector 4 220,100 200x100; Freeform: Shape 5 570,100 150x120; Rectangle 6 770,300 200x100 'with own margins'; Table 7 620,200 300x60"),
            ("high", 960, 720, "960x720 | Titel 1 200,118.75 400x104.37 'Title'; Inhaltsplatzhalter 2 66,191.67 828x456.83 'Body/More'; TextBox 3 40,550 300x55.74 'one/two'; Straight Arrow Connector 4 100,190 200x100; Freeform: Shape 5 450,190 150x120; Rectangle 6 650,390 200x100 'with own margins'; Table 7 500,290 300x60"),
        ];
        // Where tables, charts and diagrams stand that are told no place (as PowerPoint puts them).
        foreach (var (width, height, wanted) in new[]
        {
            (960.0, 540.0, "160,56.67 640x58.4 160,56.67 640x426.67 160,56.67 640x426.67"), (720, 540, "120,110 480x58.4 120,110 480x320 120,110 480x320"),
            (1000, 400, "166.67,111.11 666.67x58.4 166.67,111.11 666.67x177.78 166.67,111.11 666.67x177.78"), (540, 720, "90,240 360x58.4 90,240 360x240 90,240 360x240"),
        })
        {
            using var deck = PresentationDocument.New(width, height);
            var on = deck.AddSlide(1, "Blank");
            Is($"usual places on {N(width)} by {N(height)}", wanted, string.Join(' ', new[]
            {
                deck.AddTable(on, 2, 2), deck.AddChart(on, FreeSlate.Xlsx.ChartKind.Column, new object?[,] { { null, "a" }, { "b", 1 } }), deck.AddSmartArt(on, "process1", "One\nTwo"),
            }.Select(Place)));
        }
        foreach (var (name, width, height, wanted) in all)
        {
            using var deck = Sized();
            Does("slides " + name, deck, () => deck.SetSlideSize(width, height), Its, wanted);
            Asks("PageSetup.SlideWidth", width);
            Asks("PageSetup.SlideHeight", height);
            for (var i = 0; i < deck.Objects(deck.Slides[0]).Count; i++)
            {
                var shape = deck.Objects(deck.Slides[0])[i];
                Asks($"Slides[1].Shapes[{i + 1}].Left", Math.Round(shape.Left, 2));
                Asks($"Slides[1].Shapes[{i + 1}].Top", Math.Round(shape.Top, 2));
                Asks($"Slides[1].Shapes[{i + 1}].Width", Math.Round(shape.Width, 2));
                Asks($"Slides[1].Shapes[{i + 1}].Height", Math.Round(shape.Height, 2));
            }
            Keep("size-" + name, deck);
        }
        // Groups with their members, diagrams, the margins shapes say themselves, and the letters of tables, as PowerPoint sizes them in a file it opened.
        using (var deck = PresentationDocument.Open(Corpus("transforms")))
        {
            string All(PresentationDocument d)
            {
                var objects = d.Objects(d.Slides[1]);
                var (said, table) = (objects.First(o => o.Name == "said"), objects.First(o => o.Name == "table").Table!);
                static string Margins(SlideShape shape) => shape.Room!.Margins is var (left, top, right, bottom) ? $"{N(left)} {N(top)} {N(right)} {N(bottom)}" : "";
                string Letters(int column) => N(d.FormatAt(table[0, column].Paragraphs[0], 0).Size ?? 0);
                var group = objects.First(o => o.Kind == SlideShapeKind.Group);
                return $"{Place(group)}, its first {Place(group.Members[0])}; margins {Margins(said)}, left out {Margins(objects.First(o => o.Name == "left out"))}; letters {Letters(0)} {Letters(1)}; "
                    + $"diagram {Place(objects.First(o => o.Kind == SlideShapeKind.SmartArt))} {Extent(d, "One")}";
            }
            var slide = deck.Slides[1];
            deck.Together(() =>
            {
                var said = deck.AddShape(slide, "rect", 20, 420, 200, 80, "margins");
                (said.Name, said.Room!.Margins) = ("said", (20, 10, 4, 8));
                deck.AddShape(slide, "rect", 240, 420, 200, 80, "usual").Name = "left out";
                var table = deck.AddTable(slide, 1, 2, 500, 420, 200, 40);
                table.Name = "table";
                table.Table![0, 0].Text = "said";
                table.Table[0, 0].Format(new TextFormatting { Size = 13 });
                table.Table[0, 1].Text = "usual";
                deck.AddSmartArt(slide, "process1", "One\nTwo\nThree", 560, 20, 360, 160);
            });
            Does("slides smaller: groups, diagrams, margins, tables", deck, () => deck.SetSlideSize(720, 540), All,
                "75,142.5 240x180 turned 20, its first 94.91,119.56 90x90 turned 20; margins 15 7.5 3 6, left out 7.2 3.6 7.2 3.6; letters 10 10; diagram 420,82.5 270x120 270");
            Asks("Slides[2].Shapes[1].Left", 75.0);
            Asks("Slides[2].Shapes[1].Top", 142.5);
            Asks("Slides[2].Shapes[1].Width", 240.0);
            Asks("Slides[2].Shapes[1].Height", 180.0);
            Keep("size-groups", deck);
        }
        using var refused = Sized();
        Refused<ArgumentOutOfRangeException>("a slide of half an inch", () => refused.SetSlideSize(36, 540));
    }
}
