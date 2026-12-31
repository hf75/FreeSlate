using FreeSlate;

namespace XlsxCheck.Slides;

// Shapes on slides: the values are PowerPoint 365's own for the same steps.
public sealed partial class SlideSteps
{
    void Shapes()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(1, deck.Layouts[6].Part);
        string All(PresentationDocument d) => string.Join("; ", d.Objects(d.Slides[1]).Select(Told));
        SlideShape It(string name, PresentationDocument? d = null) => At(d ?? deck, 1, name);

        Does("a rectangle", deck, () => deck.AddShape(slide, "rect", 100, 100, 120, 60), All, "Shape 'Rectangle 1' 100,100 120x60");
        Does("a star with text", deck, () => deck.AddShape(slide, "star5", 300, 100, 100, 100, "one\ntwo\vlines"), d => $"{Told(It("Star: 5 Points 2", d))} {It("Star: 5 Points 2", d).Text}", "Shape 'Star: 5 Points 2' 300,100 100x100 one\ntwo\vlines");
        Asks("""Slides[2].Shapes["Rectangle 1"].AutoShapeType""", 1);
        Asks("""Slides[2].Shapes["Rectangle 1"].Fill.ForeColor.ObjectThemeColor""", 5);
        Asks("""Slides[2].Shapes["Rectangle 1"].Line.ForeColor.Brightness""", 0);
        Asks("""Slides[2].Shapes["Rectangle 1"].TextFrame2.VerticalAnchor""", 3);
        Asks("""Slides[2].Shapes["Star"].AutoShapeType""", 92);
        Asks("""Slides[2].Shapes["Star"].TextFrame.TextRange.Text""", "one\rtwo\vlines");
        Asks("""Slides[2].Shapes["Star"].TextFrame.TextRange.ParagraphFormat.Alignment""", 2);

        // The steps of PowerPoint's object model with the same shape: what is turned grows about its own left side, and a mirror turns it the other way.
        Does("turned", deck, () => It("Rectangle 1").Rotation = 30, d => Place(It("Rectangle 1", d)), "100,100 120x60 turned 30");
        Does("made wider", deck, () => It("Rectangle 1").Width = 200, d => Place(It("Rectangle 1", d)), "94.64,120 200x60 turned 30");
        Does("made higher", deck, () => It("Rectangle 1").Height = 100, d => Place(It("Rectangle 1", d)), "84.64,117.32 200x100 turned 30");
        Does("mirrored", deck, () => It("Rectangle 1").Flip(), d => Place(It("Rectangle 1", d)), "84.64,117.32 200x100 turned 330 across");
        Does("moved", deck, () => It("Rectangle 1").Left = 50, d => Place(It("Rectangle 1", d)), "50,117.32 200x100 turned 330 across");
        Asks("""Slides[2].Shapes["Rectangle 1"].Left""", 50);
        Asks("""Slides[2].Shapes["Rectangle 1"].Top""", 117.32);
        Asks("""Slides[2].Shapes["Rectangle 1"].Width""", 200);
        Asks("""Slides[2].Shapes["Rectangle 1"].Rotation""", 330);
        Asks("""Slides[2].Shapes["Rectangle 1"].HorizontalFlip""", -1);

        Does("keeps its ratio", deck, () => It("Star: 5 Points 2").KeepsRatio = true, d => It("Star: 5 Points 2", d).KeepsRatio.ToString(), "True");
        Does("wider and so higher", deck, () => It("Star: 5 Points 2").Width = 150, d => Place(It("Star: 5 Points 2", d)), "300,100 150x150");
        Does("a name", deck, () => It("Star: 5 Points 2").Name = "Star", d => It("Star", d).Name, "Star");
        Does("a description", deck, () => deck.Together(() => (It("Star").Description, It("Star").Title) = ("A star", "Star!")), d => $"{At(d, 1, "Star").Description} {At(d, 1, "Star").Title}", "A star Star!");
        Does("hidden", deck, () => It("Star").Hidden = true, d => It("Star", d).Hidden.ToString(), "True");
        Asks("""Slides[2].Shapes["Star"].Name""", "Star");
        Asks("""Slides[2].Shapes["Star"].AlternativeText""", "A star");
        Asks("""Slides[2].Shapes["Star"].Title""", "Star!");
        Asks("""Slides[2].Shapes["Star"].Visible""", 0);
        Asks("""Slides[2].Shapes["Star"].LockAspectRatio""", -1);
        Does("decorative", deck, () => It("Rectangle 1").Decorative = true, d => It("Rectangle 1", d).Decorative.ToString(), "True");
        Asks("""Slides[2].Shapes["Rectangle 1"].Decorative""", -1);

        // A line keeps its two ends, whichever way it goes.
        Does("a line", deck, () => deck.AddLine(slide, 300, 300, 200, 350), d => $"{Told(It("Straight Connector 3", d))} {It("Straight Connector 3", d).Ends}", "Connector 'Straight Connector 3' 200,300 100x50 across ((300, 300), (200, 350))");
        Asks("""Slides[2].Shapes["Straight Connector 3"].Type""", 9);
        Asks("""Slides[2].Shapes["Straight Connector 3"].HorizontalFlip""", -1);
        Asks("""Slides[2].Shapes["Straight Connector 3"].Line.ForeColor.ObjectThemeColor""", 5);

        // An outline of its own: a closed one is filled, an open one is a line.
        Does("an outline", deck, () => deck.AddFreeform(slide, "M 400 300 L 500 300 C 540 300 540 380 500 380 L 400 380 Z"), d => Told(It("Freeform: Shape 4", d)), "Shape 'Freeform: Shape 4' 400,300 130x80");
        Does("an open outline", deck, () => deck.AddFreeform(slide, "M 600 300 L 650 350 L 700 300"), d => Told(It("Freeform: Shape 5", d)), "Shape 'Freeform: Shape 5' 600,300 100x50");
        Asks("""Slides[2].Shapes["Freeform: Shape 4"].Type""", 5);
        Asks("""Slides[2].Shapes["Freeform: Shape 4"].Fill.Visible""", -1);
        Asks("""Slides[2].Shapes["Freeform: Shape 4"].Nodes.Count""", 6);
        Asks("""Slides[2].Shapes["Freeform: Shape 5"].Fill.Visible""", 0);
        Asks("""Slides[2].Shapes["Freeform: Shape 5"].Width""", 100);

        // The order.
        string Order(PresentationDocument d) => Tree(d.Objects(d.Slides[1]));
        Does("to the front", deck, () => It("Rectangle 1").BringToFront(), Order, "Star, Straight Connector 3, Freeform: Shape 4, Freeform: Shape 5, Rectangle 1");
        Does("one step back", deck, () => It("Rectangle 1").SendBackward(), Order, "Star, Straight Connector 3, Freeform: Shape 4, Rectangle 1, Freeform: Shape 5");
        Does("to the back", deck, () => It("Freeform: Shape 5").SendToBack(), Order, "Freeform: Shape 5, Star, Straight Connector 3, Freeform: Shape 4, Rectangle 1");
        Does("one step forward", deck, () => It("Star").BringForward(), Order, "Freeform: Shape 5, Straight Connector 3, Star, Freeform: Shape 4, Rectangle 1");
        Is("its place", 2, It("Star").Order);
        Asks("""Slides[2].Shapes["Star"].ZOrderPosition""", 3);
        Asks("""Slides[2].Shapes["Rectangle 1"].ZOrderPosition""", 5);
        Keep("shapes", deck);

        // Text set anew looks as the first paragraph did.
        var words = deck.Objects(deck.Slides[3]).First(o => o.Paragraphs.Count > 0);
        var had = words.Paragraphs[0];
        Does("text set anew", deck, () => At(deck, 3, words.Name).Text = "First\nSecond", d => At(d, 3, words.Name).Text ?? "", "First\nSecond");
        Is("the paragraph is the one it was", had, words.Paragraphs[0]);
        Does("bold throughout", deck, () => words.Format(new TextFormatting { Bold = true, Color = "C00000" }), d => At(d, 3, words.Name).Text ?? "", "First\nSecond");

        Refused<ArgumentException>("a shape nobody knows", () => deck.AddShape(slide, "blob", 0, 0, 10, 10));
        Refused<ArgumentException>("a shape on no slide", () => deck.AddShape(12345, "rect", 0, 0, 10, 10));
        Refused<ArgumentOutOfRangeException>("a shape less than empty", () => deck.AddShape(slide, "rect", 0, 0, -10, 10));
        Refused<ArgumentException>("a path that draws nothing", () => deck.AddFreeform(slide, "M 10 10"));
        Refused<InvalidOperationException>("text for a line", () => It("Straight Connector 3").Text = "x");
        var gone = deck.AddShape(slide, "rect", 0, 0, 10, 10);
        gone.Delete();
        Is("deleted", true, gone.IsDeleted);
        Refused<InvalidOperationException>("a shape that is gone", () => gone.Left = 5);
        Is("nothing was changed by what was refused", "Rectangle 1", It("Rectangle 1").Name);
    }

    void Connectors()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(1, deck.Layouts[6].Part);
        var (a, b) = (deck.AddShape(slide, "rect", 100, 100, 100, 60), deck.AddShape(slide, "rect", 400, 300, 100, 60));
        string Way(PresentationDocument d, string name) => At(d, 1, name) is var c ? $"{c.Preset} {Place(c)}" : "";

        Is("the places a rectangle has", "(150, 100) (100, 130) (150, 160) (200, 130)", string.Join(' ', a.Sites));
        Does("an elbow between two", deck, () => deck.Connect(slide, ConnectorKind.Elbow, a, b, 3, 1), d => Way(d, "Connector: Elbow 3"), "bentConnector3 200,130 200x200");
        Does("one shape moved", deck, () => At(deck, 1, "Rectangle 2").Place(400, 60, 100, 60), d => Way(d, "Connector: Elbow 3"), "bentConnector3 200,90 200x40 down");
        Asks("Slides[2].Shapes[3].ConnectorFormat.EndConnectionSite", 2);
        Asks("Slides[2].Shapes[3].ConnectorFormat.EndConnectedShape.Name", "Rectangle 2");
        Asks("Slides[2].Shapes[3].ConnectorFormat.Type", 2);
        Asks("Slides[2].Shapes[3].Top", 90);
        Does("the nearest places", deck, () => deck.Connect(slide, ConnectorKind.Straight, a, b), d => $"{Way(d, "Straight Arrow Connector 4")} {At(d, 1, "Straight Arrow Connector 4").Begin?.Site} {At(d, 1, "Straight Arrow Connector 4").End?.Site}", "straightConnector1 200,90 200x40 down 3 1");
        Asks("Slides[2].Shapes[4].ConnectorFormat.Type", 1);
        Asks("Slides[2].Shapes[4].ConnectorFormat.BeginConnectionSite", 4);

        // One end held, on each side of a rectangle (measured with a connector from 300, 300 to 420, 380; PowerPoint says the last four with a half turn more and mirrored the other way, which is the same line).
        string[] held = ["bentConnector3 145,105 280x270 turned 270 across", "bentConnector3 100,130 320x250 turned 180 both ways", "bentConnector2 175,135 220x270 turned 270 across", "bentConnector2 200,130 220x250"];
        for (var site = 0; site < 4; site++)
        {
            var loose = deck.AddConnector(slide, ConnectorKind.Elbow, 300, 300, 420, 380);
            loose.Connect(a, site, begins: true);
            Is($"only the beginning held at {site}", held[site], $"{loose.Preset} {Place(loose)}");
            loose.Delete();
        }
        string[] ends = ["bentConnector2 125,125 200x150 turned 90 across", "bentConnector2 100,130 200x170 both ways", "bentConnector2 150,160 150x140 both ways", "bentConnector2 165,165 170x100 turned 90 across"];
        for (var site = 0; site < 4; site++)
        {
            var loose = deck.AddConnector(slide, ConnectorKind.Elbow, 300, 300, 420, 380);
            loose.Connect(a, site, begins: false);
            Is($"only the end held at {site}", ends[site], $"{loose.Preset} {Place(loose)}");
            loose.Delete();
        }

        Does("let go", deck, () => At(deck, 1, "Connector: Elbow 3").Disconnect(begins: true), d => $"{Way(d, "Connector: Elbow 3")} {At(d, 1, "Connector: Elbow 3").Begin == null}", "bentConnector3 200,90 200x40 down True");
        Asks("Slides[2].Shapes[3].ConnectorFormat.BeginConnected", 0);
        Keep("connectors", deck);
        Does("a shape taken away lets go", deck, () => a.Delete(), d => $"{Tree(d.Objects(d.Slides[1]))} {At(d, 1, "Straight Arrow Connector 4").Begin == null}", "Rectangle 2, Connector: Elbow 3, Straight Arrow Connector 4 True");
        Refused<InvalidOperationException>("a place the shape has not", () => At(deck, 1, "Straight Arrow Connector 4").Connect(b, 4, true));
        Refused<InvalidOperationException>("a rectangle connected", () => b.Connect(b, 0, true));
    }

    void Groups()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(1, deck.Layouts[6].Part);
        string Order(PresentationDocument d) => Tree(d.Objects(d.Slides[1]));
        string Places(PresentationDocument d) => string.Join("; ", d.Objects(d.Slides[1]).SelectMany(o => o.Members.Prepend(o)).Select(Place));
        foreach (var (left, top) in new[] { (100, 100), (200, 120), (300, 140), (420, 200) })
            deck.AddShape(slide, "rect", left, top, 50, 40);
        At(deck, 1, "Rectangle 2").Rotation = 90;

        // A group stands where its uppermost member stood, and is as large as the boxes of its members, those turned by a quarter standing up.
        Does("grouped", deck, () => deck.Group(slide, At(deck, 1, "Rectangle 1"), At(deck, 1, "Rectangle 2"), At(deck, 1, "Rectangle 3")), Order, "Group 5 [Rectangle 1, Rectangle 2, Rectangle 3], Rectangle 4");
        Is("the group's place", "100,100 250x80", Place(At(deck, 1, "Group 5")));
        Does("a group moved and made larger", deck, () => At(deck, 1, "Group 5").Place(50, 50, 500, 160), Places,
            "50,50 500x160; 50,50 100x80; 250,90 100x80 turned 90; 450,130 100x80; 420,200 50x40");
        Asks("Slides[2].Shapes[1].GroupItems.Count", 3);
        Asks("Slides[2].Shapes[1].Left", 50);
        Asks("Slides[2].Shapes[1].Width", 500);
        Asks("Slides[2].Shapes[1].GroupItems[2].Left", 250);
        Asks("Slides[2].Shapes[1].GroupItems[2].Top", 90);
        Asks("Slides[2].Shapes[1].GroupItems[2].Width", 100);
        Asks("Slides[2].Shapes[1].GroupItems[3].Left", 450);
        Keep("groups", deck);
        Does("a member moved", deck, () => At(deck, 1, "Rectangle 3").Left = 600, d => Place(At(d, 1, "Group 5")), "50,50 650x160");
        Does("ungrouped", deck, () => At(deck, 1, "Group 5").Ungroup(), d => $"{Order(d)} {Place(At(d, 1, "Rectangle 2"))}", "Rectangle 1, Rectangle 2, Rectangle 3, Rectangle 4 250,90 100x80 turned 90");
        deck.Undo();
        Does("a member taken away", deck, () => At(deck, 1, "Rectangle 3").Delete(), d => $"{Order(d)} {Place(At(d, 1, "Group 5"))}", "Group 5 [Rectangle 1, Rectangle 2], Rectangle 4 50,50 290x130");
        Does("one that is left alone", deck, () => At(deck, 1, "Rectangle 2").Delete(), Order, "Rectangle 1, Rectangle 4");
        Refused<InvalidOperationException>("a placeholder grouped", () => deck.Group(deck.Slides[0], [.. deck.Objects(deck.Slides[0]).Select(o => o.Id)]));
        Refused<ArgumentException>("one shape grouped", () => deck.Group(slide, At(deck, 1, "Rectangle 1")));
        Is("nothing changed", "Rectangle 1, Rectangle 4", Order(deck));

        // Lined up by what they cover, spread by their boxes.
        using var second = PresentationDocument.Open(Corpus("text-basic"));
        slide = second.AddSlide(1, second.Layouts[6].Part);
        var ids = new[] { ("rect", 100, 100, 60, 40), ("ellipse", 300, 150, 80, 50), ("triangle", 220, 60, 40, 90) }.Select(s => (uint)second.AddShape(slide, s.Item1, s.Item2, s.Item3, s.Item4, s.Item5)).ToList();
        string Spread(PresentationDocument d) => string.Join(' ', d.Objects(d.Slides[1]).Select(o => $"{N(o.Left)},{N(o.Top)}"));
        Does("lined up at the left", second, () => second.Align(slide, ids, ShapeAlignment.Left), Spread, "100,100 100,150 100,60");
        second.Undo();
        Does("lined up in the middle", second, () => second.Align(slide, ids, ShapeAlignment.Middle), Spread, "100,110 300,105 220,85");
        Does("spread across", second, () => second.Distribute(slide, ids), Spread, "100,110 300,105 210,85");
        Does("spread over the slide", second, () => second.Distribute(slide, ids, toSlide: true), Spread, "195,110 685,105 450,85");
        Refused<ArgumentException>("two spread", () => second.Distribute(slide, ids[..2]));
    }

    void Copies()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(1, deck.Layouts[6].Part);
        string All(PresentationDocument d) => string.Join("; ", d.Objects(d.Slides[1]).Select(o => $"{o.Name} {Place(o)}"));
        var box = deck.AddShape(slide, "roundRect", 100, 100, 100, 50, "copied");
        Does("a copy beside it", deck, () => box.Duplicate(), All, "Rectangle: Rounded Corners 1 100,100 100x50; Rectangle: Rounded Corners 2 112,112 100x50");
        deck.Connect(slide, ConnectorKind.Straight, box, At(deck, 1, "Rectangle: Rounded Corners 2"), 2, 0);
        var group = deck.Group(slide, [.. deck.Objects(slide).Select(o => o.Id)]);
        Does("a group copied", deck, () => group.CopyTo(slide, 300, 300), d => string.Join(' ', d.Objects(d.Slides[1])[1].Members.Append(d.Objects(d.Slides[1])[1]).Select(o => o.Id)), "7 8 9 6");
        Is("the ties are the copies'", "7 8", $"{deck.Objects(slide)[1].Members[2].Begin?.Shape.Id} {deck.Objects(slide)[1].Members[2].End?.Shape.Id}");
        Asks("Slides[2].Shapes[2].GroupItems[3].ConnectorFormat.BeginConnectedShape.Id", 7);
        Asks("Slides[2].Shapes[2].GroupItems[1].TextFrame.TextRange.Text", "copied");

        // A copy of a title on a slide without a place for it is a text box that looks as the title did.
        var title = deck.Placeholder(deck.Slides[2], PlaceholderKind.Title)!;
        Does("a title where there is none", deck, () => title.CopyTo(slide), d => d.Objects(d.Slides[1])[2] is var o ? $"{o.Placeholder} {o.Kind} {o.Text == title.Text} {Place(o) == Place(title)}" : "", " Shape True True");
        Asks("Slides[2].Shapes[3].Type", 17);
        Asks("Slides[2].Shapes[3].TextFrame.TextRange.Font.Size", 44);
        Asks("Slides[2].Shapes[3].TextFrame.VerticalAnchor", 3);
        // Where its slide has lost its title it is one again.
        var other = deck.AddSlide(2, deck.Layouts[1].Part);
        deck.Placeholder(other, PlaceholderKind.Title)!.Delete();
        Does("a title where one is missing", deck, () => title.CopyTo(other), d => d.Objects(d.Slides[2]).Last() is var o ? $"{o.Placeholder} {o.Text == title.Text}" : "", "Title True");
        Asks("Slides[3].Shapes[2].Type", 14);
        Keep("copies", deck);

        // Pictures and charts are taken along into another presentation, whatever their files are called there.
        using var from = PresentationDocument.Open(Corpus("charts"));
        var chart = from.Slides.SelectMany(s => from.Objects(s)).First(o => o.Kind == SlideShapeKind.Chart);
        using var pictures = PresentationDocument.Open(Corpus("pictures"));
        var picture = pictures.Slides.SelectMany(s => pictures.Objects(s)).First(o => o.Kind == SlideShapeKind.Picture);
        using var to = PresentationDocument.Open(Corpus("text-basic"));
        slide = to.AddSlide(1, to.Layouts[6].Part);
        Does("a chart from another", to, () => chart.CopyTo(to, slide), d => d.Objects(d.Slides[1])[0].Kind.ToString(), "Chart");
        Does("a picture from another", to, () => picture.CopyTo(to, slide, 20, 20), d => d.Objects(d.Slides[1])[1] is var o ? $"{o.Kind} {N(o.Left)}" : "", "Picture 20");
        Asks("Slides[2].Shapes[1].HasChart", -1);
        Asks("Slides[2].Shapes[1].Chart.SeriesCollection().Count", 3);
        Asks("Slides[2].Shapes[2].Type", 13);
        Keep("copies-from", to);
    }
}
