using FreeSlate;
using FreeSlate.Pptx.SmartArt;

namespace XlsxCheck.Slides;

// SmartArt: new diagrams, their points, layouts, colors and styles.
public sealed partial class SlideSteps
{
    static string Drawn(SlideShape? shape) => shape?.SmartArt is { } art ? $"{art.Layout} {art.Colors} {art.Style} {art.Outline.Replace("\n", "/").Replace("\t", ">")}" : "no diagram";

    void Diagrams()
    {
        using var deck = PresentationDocument.Open(Corpus("text-basic"));
        var slide = deck.AddSlide(1, deck.Layouts[6].Part);
        SlideShape Its(PresentationDocument d, int number, int index = 0) => d.Objects(d.Slides[number])[index];
        string One(PresentationDocument d) => $"{Told(Its(d, 1))} {Drawn(Its(d, 1))} {Entries(d, "ppt/diagrams/").Count(n => !n.Contains("_rels", StringComparison.Ordinal))}";
        Does("a diagram", deck, () => deck.AddSmartArt(slide, "process1", "Plan\nBuild\n\tTest\nShip"), One, "SmartArt 'Diagram 1' 160,56.67 640x426.67 process1 accent1_2 simple1 Plan/Build/>Test/Ship 5");
        Asks("Slides[2].Shapes[1].HasSmartArt", -1);
        Asks("Slides[2].Shapes[1].SmartArt.AllNodes.Count", 4);
        Asks("Slides[2].Shapes[1].SmartArt.AllNodes(3).TextFrame2.TextRange.Text", "Test");
        Asks("Slides[2].Shapes[1].SmartArt.AllNodes(3).Level", 2);
        Refused<ArgumentException>("a layout there is none of", () => deck.AddSmartArt(slide, "no such layout"));
        Refused<InvalidOperationException>("a change of the diagram that is read", () => Its(deck, 1).SmartArt!.Outline = "x");

        // Many changes are one, and arranged once.
        slide = deck.AddSlide(2, deck.Layouts[6].Part);
        var shape = deck.AddSmartArt(slide, "cycle2", "One\nTwo\nThree", 40, 40, 500, 400);
        string Two(PresentationDocument d) => Drawn(Its(d, 2));
        Does("its layout, colors, style and points", deck, () => shape.ChangeSmartArt(art =>
        {
            art.Layout = "chevron1";
            art.Colors = "colorful1";
            art.Style = "3d1";
            art.Points[0].Text = "First";
            art.Points[2].Delete();
            art.Add("Last").AddBelow("of all");
        }), Two, "chevron1 colorful1 3d1 First/Two/Last/>of all");
        Asks("Slides[3].Shapes[1].SmartArt.AllNodes.Count", 4);
        Asks("Slides[3].Shapes[1].SmartArt.AllNodes(1).TextFrame2.TextRange.Text", "First");
        Does("nothing set by hand", deck, () => shape.ChangeSmartArt(art => art.Reset()), Two, "chevron1 accent1_2 simple1 First/Two/Last/>of all");
        var file = deck.ToArray();
        shape.ChangeSmartArt(_ => { });
        Is("a change that changes nothing", "", Other(file, deck.ToArray()));
        Is("many layouts", "", string.Join(' ', Library.LayoutNames.Where((_, i) => i % 12 == 5).Where(name =>
        {
            shape.ChangeSmartArt(art => art.Layout = name);
            return shape.SmartArt!.Layout != name;
        })));
        shape.ChangeSmartArt(art => art.Layout = "hierarchy1");
        // Its shapes are arranged anew for another size, and stay as they are for another place.
        Does("a diagram made smaller", deck, () => shape.Place(40, 40, 300, 240), d => $"{Place(Its(d, 2))} to {Extent(d, "First")}", "40,40 300x240 to 300");
        file = deck.ToArray();
        shape.Left = 60;
        Is("a diagram moved: what changes", "ppt/slides/slide7.xml", Other(file, deck.ToArray()));
        shape.Place(40, 40, 500, 400);

        // Into a placeholder, copied, deleted.
        slide = deck.AddSlide(3, deck.Layouts[1].Part);
        var place = deck.Placeholder(slide, PlaceholderKind.Content) ?? deck.Objects(slide)[1];
        var (box, named) = (Place(place), place.Name);
        Does("a diagram in a placeholder", deck, () => place.SetSmartArt("list1", "a\nb"), d => $"{Told(Its(d, 3, 1))} {Drawn(Its(d, 3, 1))}", $"SmartArt '{named}' {box} list1 accent1_2 simple1 a/b");
        Asks("Slides[4].Shapes[2].PlaceholderFormat.ContainedType", 24);
        slide = deck.AddSlide(4, deck.Layouts[6].Part);
        var copy = shape.CopyTo(slide);
        copy.ChangeSmartArt(art => art.Points[0].Text = "Copied");
        Is("a copy and what it was made of", "hierarchy1 accent1_2 simple1 Copied/Two/Last/>of all | hierarchy1 accent1_2 simple1 First/Two/Last/>of all", Drawn(copy) + " | " + Drawn(shape));
        Is("each with shapes of its own", 20, Entries(deck, "ppt/diagrams/").Count(n => !n.Contains("_rels", StringComparison.Ordinal)));
        Does("a diagram that goes", deck, copy.Delete, d => Entries(d, "ppt/diagrams/").Count(n => !n.Contains("_rels", StringComparison.Ordinal)).ToString(), "15");
        shape.CopyTo(slide);
        Asks("Slides[5].Shapes[1].SmartArt.AllNodes(1).TextFrame2.TextRange.Text", "First");
        Keep("diagrams", deck);
    }

    /// <summary>How far to the right the shapes reach of the diagram that shows a text, in points from its left edge.</summary>
    static string Extent(PresentationDocument d, string text)
    {
        System.Xml.Linq.XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        var file = d.ToArray();
        var drawing = Entries(d, "ppt/diagrams/drawing").Select(name => System.Xml.Linq.XDocument.Load(new MemoryStream(Entry(file, name)))).First(x => x.Descendants(a + "t").Any(t => t.Value == text));
        return N(drawing.Descendants(a + "xfrm").Max(x => ((double?)x.Element(a + "off")?.Attribute("x") ?? 0) + ((double?)x.Element(a + "ext")?.Attribute("cx") ?? 0)) / 12700);
    }

    /// <summary>Diagrams PowerPoint made, changed.</summary>
    void DiagramsTheirs()
    {
        using var deck = PresentationDocument.Open(Corpus("smartart"));
        var shapes = deck.Slides.SelectMany(s => deck.Objects(s)).Where(s => s.Kind == SlideShapeKind.SmartArt).ToList();
        foreach (var shape in shapes)
        {
            var (number, file) = (deck.Slides.ToList().FindIndex(s => s.Id == shape.Slide) + 1, deck.ToArray());
            var count = shape.SmartArt!.AllPoints.Count;
            Is($"slide {number}: reading alone changes nothing", "", Other(file, deck.ToArray()));
            shape.ChangeSmartArt(_ => { });
            Is($"slide {number}: a change that changes nothing", "", Other(file, deck.ToArray()));
            Does($"slide {number}: another text", deck, () => shape.ChangeSmartArt(art => art.AllPoints[0].Text = "Changed"), d => d.Shape(shape.Slide, shape.Id)?.SmartArt?.AllPoints[0].Text ?? "none", "Changed");
            var changed = Other(file, deck.ToArray());
            Is($"slide {number}: the parts changed", "data drawing", string.Join(' ', changed.Split(' ').Select(p => Path.GetFileNameWithoutExtension(p).TrimEnd("0123456789".ToCharArray())).Distinct().Order(StringComparer.Ordinal)));
            Asks($"Slides[{number}].Shapes(\"{shape.Name}\").SmartArt.AllNodes.Count", count);
            Asks($"Slides[{number}].Shapes(\"{shape.Name}\").SmartArt.AllNodes(1).TextFrame2.TextRange.Text", "Changed");
        }
        Is("diagrams", true, shapes.Count > 3);
        Keep("diagrams-theirs", deck);
    }
}
