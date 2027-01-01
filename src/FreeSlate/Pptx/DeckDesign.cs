using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Pptx;

/// <summary>
/// The master, the layouts and the theme new presentations begin with: FreeSlate's own design, for slides of any size. Titles stand at the left with a short line of the first accent below them, contents fill the
/// slide between even margins; the kinds of layouts and the numbers of their places are those PowerPoint's own have, so that slides keep their contents when they go from one to the other.
/// </summary>
sealed class DeckDesign
{
    static readonly XNamespace A = Ns.A, P = Ns.P;

    readonly double width, height, share;
    readonly string language;

    /// <param name="width">The slides' width in points.</param>
    /// <param name="height">The slides' height in points.</param>
    public DeckDesign(double width, double height, string language)
    {
        (this.width, this.height, this.language) = (width, height, language);
        // Letters are as large as on a slide of 540 points, on narrower ones smaller.
        share = Math.Min(height / 540, width / 720);
    }

    /// <summary>A place on the slide in points.</summary>
    readonly record struct Box(double X, double Y, double Width, double Height);

    // ---- Measures: across in parts of the width, down in points of a slide 540 high.

    double Down(double points) => points * height / 540;
    double Edge => width * 0.055;
    double Inner => width - 2 * Edge;
    double Gap => width * 0.025;
    int Size(double points) => (int)Math.Max(1, Math.Round(points * share)) * 100;

    Box Title => new(Edge, Down(24), Inner, Down(78));
    Box Body => new(Edge, Down(124), Inner, Down(350));
    Box Date => new(Edge, Down(496), width * 0.2, Down(24));
    Box Footer => new(width * 0.29, Down(496), width * 0.42, Down(24));
    Box Number => new(width - Edge - width * 0.12, Down(496), width * 0.12, Down(24));

    static long Emu(double points) => (long)Math.Round(points * Units.EmuPerPoint);

    // ---- Pieces

    static XElement Pair(string name, string first, long one, string second, long other) => new(A + name, new XAttribute(first, one), new XAttribute(second, other));

    static XElement Transform(Box box) => new(A + "xfrm", Pair("off", "x", Emu(box.X), "y", Emu(box.Y)), Pair("ext", "cx", Emu(box.Width), "cy", Emu(box.Height)));

    static XElement Rectangle => new(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst"));

    static XElement Paint(string color, int? mod = null, int? off = null) => new(A + "solidFill", new XElement(A + "schemeClr", new XAttribute("val", color),
        mod == null ? null : new XElement(A + "lumMod", new XAttribute("val", mod)), off == null ? null : new XElement(A + "lumOff", new XAttribute("val", off))));

    static XElement Quiet => Paint("tx1", 65000, 35000);

    /// <summary>A colored bar without a line: an ornament of the design.</summary>
    static XElement Bar(string name, Box box, string color = "accent1") => new(P + "sp",
        new XElement(P + "nvSpPr", new XElement(P + "cNvPr", new XAttribute("id", 0), new XAttribute("name", name)), new XElement(P + "cNvSpPr"), new XElement(P + "nvPr", new XAttribute("userDrawn", 1))),
        new XElement(P + "spPr", Transform(box), Rectangle, Paint(color), new XElement(A + "ln", new XElement(A + "noFill"))),
        new XElement(P + "txBody", new XElement(A + "bodyPr", new XAttribute("rtlCol", 0), new XAttribute("anchor", "ctr")), new XElement(A + "lstStyle"), new XElement(A + "p", new XElement(A + "endParaRPr", new XAttribute("lang", "en-US")))));

    /// <summary>The short line below a title, as wide as two letters, where the title's text begins.</summary>
    XElement Dash(Box title) => Bar("Line", new Box(title.X + 7.2, title.Y + title.Height + Down(3), 44 * share, 3 * share));

    static XElement Run(string text) => new(A + "r", new XElement(A + "rPr", new XAttribute("lang", "en-US")), new XElement(A + "t", text));

    internal static readonly string[] Levels = ["Text of the first level", "Second level", "Third level", "Fourth level", "Fifth level"];

    static IEnumerable<XElement> Outline => Levels.Select((text, level) => new XElement(A + "p", level == 0 ? null : new XElement(A + "pPr", new XAttribute("lvl", level)), Run(text)));

    static XElement Field(string type, string text, string id) => new(A + "p", new XElement(A + "fld", new XAttribute("id", id), new XAttribute("type", type), new XElement(A + "rPr", new XAttribute("lang", "en-US")), new XElement(A + "t", text)),
        new XElement(A + "endParaRPr", new XAttribute("lang", "en-US")));

    /// <param name="type">The kind of the place (ST_PlaceholderType); null for any content.</param>
    /// <param name="index">Its number, by which the places of slides find theirs; 0 for titles.</param>
    /// <param name="box">Where it lies; null where its master has it.</param>
    /// <param name="body">What the room of its text says of itself: attributes, and how the text is fitted.</param>
    /// <param name="style">The levels of its text, where they differ from the master's.</param>
    static XElement Place(string name, string? type, int index, Box? box, IEnumerable<XElement> text, XObject?[]? body = null, XElement?[]? style = null, string? share = null) => new(P + "sp",
        new XElement(P + "nvSpPr", new XElement(P + "cNvPr", new XAttribute("id", 0), new XAttribute("name", name)), new XElement(P + "cNvSpPr", new XElement(A + "spLocks", new XAttribute("noGrp", 1))),
            new XElement(P + "nvPr", new XElement(P + "ph", type == null ? null : new XAttribute("type", type), share == null ? null : new XAttribute("sz", share), index == 0 ? null : new XAttribute("idx", index)))),
        new XElement(P + "spPr", box is { } at ? Transform(at) : null, box != null && body != null && body.OfType<XAttribute>().Any(a => a.Name.LocalName == "vert") ? Rectangle : null),
        new XElement(P + "txBody", new XElement(A + "bodyPr", body ?? []), new XElement(A + "lstStyle", style ?? []), text));

    /// <summary>A level of a list style that says something of the letters only.</summary>
    static XElement Letters(int level, int size, bool? bold = null, XElement? fill = null, bool plain = false, string? align = null) => new(A + $"lvl{level}pPr",
        plain ? new XAttribute("marL", 0) : null, plain ? new XAttribute("indent", 0) : null, align == null ? null : new XAttribute("algn", align), plain ? new XElement(A + "buNone") : null,
        new XElement(A + "defRPr", new XAttribute("sz", size), bold == null ? null : new XAttribute("b", bold == true ? 1 : 0), fill));

    /// <summary>The levels of a text without signs, each as large as its size says.</summary>
    XElement[] Plain(XElement fill, params double[] sizes) => [.. Enumerable.Range(1, 9).Select(level => Letters(level, Size(sizes[Math.Min(level, sizes.Length) - 1]), false, new XElement(fill), true))];

    static XElement Shrinks => new(A + "normAutofit");

    static XAttribute Anchored(string where) => new("anchor", where);

    // ---- The parts

    static XElement Page(string name, object?[] says, string? called, XElement? background, IEnumerable<XElement> shapes, params object?[] rest)
    {
        // The ids of a page's shapes count from 2, and the names carry the number before it, as PowerPoint names its own.
        var all = shapes.ToList();
        for (var i = 0; i < all.Count; i++)
        {
            var about = all[i].Descendants(P + "cNvPr").First();
            about.SetAttributeValue("id", i + 2);
            about.SetAttributeValue("name", $"{(string?)about.Attribute("name")} {(i + 1).ToString(CultureInfo.InvariantCulture)}");
        }
        return new XElement(P + name, new XAttribute(XNamespace.Xmlns + "a", A.NamespaceName), new XAttribute(XNamespace.Xmlns + "r", Ns.R.NamespaceName), new XAttribute(XNamespace.Xmlns + "p", P.NamespaceName), says,
            new XElement(P + "cSld", called == null ? null : new XAttribute("name", called), background,
                new XElement(P + "spTree",
                    new XElement(P + "nvGrpSpPr", new XElement(P + "cNvPr", new XAttribute("id", 1), new XAttribute("name", "")), new XElement(P + "cNvGrpSpPr"), new XElement(P + "nvPr")),
                    new XElement(P + "grpSpPr", new XElement(A + "xfrm", Pair("off", "x", 0, "y", 0), Pair("ext", "cx", 0, "cy", 0), Pair("chOff", "x", 0, "y", 0), Pair("chExt", "cx", 0, "cy", 0))), all)),
            rest);
    }

    static XElement Ground(string color) => new(P + "bg", new XElement(P + "bgRef", new XAttribute("idx", 1001), new XElement(A + "schemeClr", new XAttribute("val", color))));

    /// <summary>The places of the date, the footer and the number, which every layout has.</summary>
    static IEnumerable<XElement> Small(Box? date = null, Box? footer = null, Box? number = null)
    {
        yield return Place("Date Placeholder", "dt", 10, date, [new XElement(A + "p", new XElement(A + "endParaRPr", new XAttribute("lang", "en-US")))], share: "half");
        yield return Place("Footer Placeholder", "ftr", 11, footer, [new XElement(A + "p", new XElement(A + "endParaRPr", new XAttribute("lang", "en-US")))], share: "quarter");
        yield return Place("Slide Number Placeholder", "sldNum", 12, number, [Field("slidenum", "‹#›", "{5D0C8B0E-4B52-4F2A-9E1B-6C2F0A7D3E41}")], share: "quarter");
    }

    static readonly string[] Names = ["Title Slide", "Title and Content", "Section", "Two Contents", "Comparison", "Title Only", "Blank", "Content and Text", "Picture and Text"];

    /// <summary>How many layouts there are.</summary>
    public static int Count => Names.Length;

    public IEnumerable<XElement> Layouts()
    {
        XElement Heading(Box? box = null, XObject?[]? body = null, XElement? style = null, string type = "title") => Place("Title", type, 0, box, [new XElement(A + "p", Run("Title"))], body, [style]);
        XElement Content(string name, int index, Box? box, string? share = null, XElement[]? style = null) => Place(name, null, index, box, Outline, null, style, share);
        XElement Text(int index, Box box, string anchor, XElement[] style, string? share = null, string type = "body", string text = "Text") => Place(type == "subTitle" ? "Subtitle" : "Text Placeholder", type, index, box,
            [new XElement(A + "p", Run(text))], [Anchored(anchor), Shrinks], style, share);
        XElement Layout(string type, string name, XElement? background, IEnumerable<XElement> shapes) => Page("sldLayout", [new XAttribute("type", type), new XAttribute("preserve", 1), new XAttribute("userDrawn", 1)], name, background, shapes,
            new XElement(P + "clrMapOvr", new XElement(A + "masterClrMapping")));

        // The title of the whole: a bar along the left edge, large letters above the line, the rest below it.
        var opening = new Box(Edge * 1.6, Down(120), width * 0.76, Down(170));
        yield return Layout("title", Names[0], null,
        [
            Bar("Bar", new Box(0, 0, width * 0.022, height)), Dash(opening),
            Heading(opening, [Anchored("b"), Shrinks], Letters(1, Size(44)), "ctrTitle"), Text(1, new Box(opening.X, Down(308), opening.Width, Down(90)), "t", Plain(Quiet, 20, 18, 16), type: "subTitle", text: "Subtitle"), .. Small(),
        ]);

        yield return Layout("obj", Names[1], null, [Dash(Title), Heading(), Content("Content Placeholder", 1, null), .. Small()]);

        var section = new Box(Edge * 1.6, Down(150), width * 0.76, Down(130));
        yield return Layout("secHead", Names[2], Ground("bg2"),
        [
            Dash(section), Heading(section, [Anchored("b"), Shrinks], Letters(1, Size(36))), Text(1, new Box(section.X, Down(298), section.Width, Down(90)), "t", Plain(Quiet, 18, 16)), .. Small(),
        ]);

        var half = (Inner - Gap) / 2;
        var (left, right) = (Body with { Width = half }, new Box(Edge + half + Gap, Body.Y, half, Body.Height));
        XElement[] Smaller() => [Letters(1, Size(20)), Letters(2, Size(18)), Letters(3, Size(16)), Letters(4, Size(14)), Letters(5, Size(14))];
        yield return Layout("twoObj", Names[3], null, [Dash(Title), Heading(), Content("Content Placeholder", 1, left, "half", Smaller()), Content("Content Placeholder", 2, right, "half", Smaller()), .. Small()]);

        var (above, below) = (Down(34), Down(42));
        XElement[] Strong() => Plain(Paint("tx2"), 18, 16, 14).Select(l => { l.Element(A + "defRPr")!.SetAttributeValue("b", 1); return l; }).ToArray();
        yield return Layout("twoTxTwoObj", Names[4], null,
        [
            Dash(Title), Heading(), Text(1, left with { Height = above }, "b", Strong()), Content("Content Placeholder", 2, left with { Y = left.Y + below, Height = left.Height - below }, "half", Smaller()),
            Text(3, right with { Height = above }, "b", Strong(), "quarter"), Content("Content Placeholder", 4, right with { Y = right.Y + below, Height = right.Height - below }, "quarter", Smaller()), .. Small(),
        ]);

        yield return Layout("titleOnly", Names[5], null, [Dash(Title), Heading(), .. Small()]);

        yield return Layout("blank", Names[6], null, Small());

        // A narrow text beside a wide content; the picture reaches the slide's edges.
        var beside = new Box(Edge, Down(84), width * 0.3, Down(112));
        var says = new Box(Edge, Down(212), beside.Width, Down(262));
        yield return Layout("objTx", Names[7], null,
        [
            Dash(beside), Heading(beside, [Anchored("b"), Shrinks], Letters(1, Size(26))), Content("Content Placeholder", 1, new Box(Edge + width * 0.34, Down(56), width - 2 * Edge - width * 0.34, Down(418)), null, null),
            Text(2, says, "t", Plain(Quiet, 16, 14), "half"), .. Small(),
        ]);
        var picture = Place("Picture Placeholder", "pic", 1, new Box(width * 0.42, 0, width - width * 0.42, height), [new XElement(A + "p", Run("Picture"))], [Anchored("ctr")], Plain(Quiet, 16).Select(l => { l.SetAttributeValue("algn", "ctr"); return l; }).ToArray());
        yield return Layout("picTx", Names[8], null,
        [
            Dash(beside), picture, Heading(beside, [Anchored("b"), Shrinks], Letters(1, Size(26))), Text(2, says, "t", Plain(Quiet, 16, 14), "half"),
            // What stands at the slide's foot elsewhere stands below the text, off the picture.
            .. Small(new Box(Edge, Date.Y, width * 0.12, Date.Height), new Box(Edge + width * 0.12, Date.Y, width * 0.16, Date.Height), new Box(Edge + width * 0.28, Date.Y, width * 0.06, Date.Height)),
        ]);
    }

    public XElement Master(IEnumerable<string> layouts)
    {
        XObject[] Room(string anchor, XElement? fits) => [new XAttribute("vert", "horz"), new XAttribute("lIns", 91440), new XAttribute("tIns", 45720), new XAttribute("rIns", 91440), new XAttribute("bIns", 45720), new XAttribute("rtlCol", 0), Anchored(anchor), .. fits == null ? [] : new XObject[] { fits }];
        XElement Little(string align) => Letters(1, Math.Max(800, Size(10)), null, Quiet, align: align);
        long id = 2147483649;
        return Page("sldMaster", [], null, Ground("bg1"),
        [
            Place("Title Placeholder", "title", 0, Title, [new XElement(A + "p", Run("Title"))], Room("b", Shrinks)),
            Place("Text Placeholder", "body", 1, Body, Outline, Room("t", Shrinks)),
            Place("Date Placeholder", "dt", 2, Date, [new XElement(A + "p", new XElement(A + "endParaRPr", new XAttribute("lang", "en-US")))], Room("ctr", null), [Little("l")], "half"),
            Place("Footer Placeholder", "ftr", 3, Footer, [new XElement(A + "p", new XElement(A + "endParaRPr", new XAttribute("lang", "en-US")))], Room("ctr", null), [Little("ctr")], "quarter"),
            Place("Slide Number Placeholder", "sldNum", 4, Number, [Field("slidenum", "‹#›", "{5D0C8B0E-4B52-4F2A-9E1B-6C2F0A7D3E41}")], Room("ctr", null), [Little("r")], "quarter"),
        ], Map(), new XElement(P + "sldLayoutIdLst", layouts.Select(r => new XElement(P + "sldLayoutId", new XAttribute("id", id++), new XAttribute(Ns.R + "id", r)))), Styles());
    }

    static XElement Map() => new(P + "clrMap", new[] { ("bg1", "lt1"), ("tx1", "dk1"), ("bg2", "lt2"), ("tx2", "dk2") }.Concat(Enumerable.Range(1, 6).Select(i => ($"accent{i}", $"accent{i}"))).Append(("hlink", "hlink")).Append(("folHlink", "folHlink"))
        .Select(m => new XAttribute(m.Item1, m.Item2)));

    static XElement Face(string kind) => new(A + "defRPr", new XAttribute("kern", 1200), new XElement(A + "latin", new XAttribute("typeface", $"+{kind}-lt")), new XElement(A + "ea", new XAttribute("typeface", $"+{kind}-ea")), new XElement(A + "cs", new XAttribute("typeface", $"+{kind}-cs")));

    static XElement Level(int level, string kind, int size, XElement fill, double left, double indent, params XElement[] says)
    {
        var letters = Face(kind);
        letters.SetAttributeValue("sz", size);
        letters.AddFirst(fill);
        return new XElement(A + $"lvl{level}pPr", new XAttribute("marL", Emu(left)), indent == 0 ? null : new XAttribute("indent", Emu(indent)), new XAttribute("algn", "l"), new XAttribute("defTabSz", 914400), new XAttribute("rtl", 0), new XAttribute("eaLnBrk", 1),
            new XAttribute("latinLnBrk", 0), new XAttribute("hangingPunct", 1), says, letters);
    }

    static XElement Spaced(string name, string unit, int value) => new(A + name, new XElement(A + unit, new XAttribute("val", value)));

    XElement Styles()
    {
        var title = Level(1, "mj", Size(30), Paint("tx2"), 0, 0, Spaced("lnSpc", "spcPct", 92000), Spaced("spcBef", "spcPct", 0), new XElement(A + "buNone"));
        title.Element(A + "defRPr")!.SetAttributeValue("b", 1);
        double[] sizes = [24, 20, 18, 16, 16];
        // Each level begins where the text of the one above it does.
        var body = Enumerable.Range(1, 9).Select(level => Level(level, "mn", Size(sizes[Math.Min(level, 5) - 1]), Paint("tx1"), 18 * share * level, -18 * share, Spaced("lnSpc", "spcPct", 100000),
            Spaced("spcBef", "spcPts", (int)Math.Round((level == 1 ? 9 : 5) * share) * 100), new XElement(A + "buClr", new XElement(A + "schemeClr", new XAttribute("val", "accent1"))),
            new XElement(A + "buFont", new XAttribute("typeface", "Arial")), new XElement(A + "buChar", new XAttribute("char", "•"))));
        return new XElement(P + "txStyles", new XElement(P + "titleStyle", title), new XElement(P + "bodyStyle", body), new XElement(P + "otherStyle", Usual()));
    }

    /// <summary>The levels of text that stands in no place: in boxes and shapes.</summary>
    IEnumerable<XElement> Usual() => Enumerable.Range(1, 9).Select(level => Level(level, "mn", 1800, Paint("tx1"), 36 * (level - 1), 0)).Prepend(new XElement(A + "defPPr", new XElement(A + "defRPr", new XAttribute("lang", language))));

    public XElement Presentation(string master) => new(P + "presentation", new XAttribute(XNamespace.Xmlns + "a", A.NamespaceName), new XAttribute(XNamespace.Xmlns + "r", Ns.R.NamespaceName), new XAttribute(XNamespace.Xmlns + "p", P.NamespaceName),
        new XAttribute("saveSubsetFonts", 1), new XElement(P + "sldMasterIdLst", new XElement(P + "sldMasterId", new XAttribute("id", 2147483648), new XAttribute(Ns.R + "id", master))),
        new XElement(P + "sldSz", new XAttribute("cx", Emu(width)), new XAttribute("cy", Emu(height)), (Emu(width), Emu(height)) == (9144000, 6858000) ? new XAttribute("type", "screen4x3") : null),
        new XElement(P + "notesSz", new XAttribute("cx", 6858000), new XAttribute("cy", 9144000)), new XElement(P + "defaultTextStyle", Usual()));

    public static XElement Theme(string headings, string font)
    {
        XElement Colored(string name, string color) => new(A + name, new XElement(A + "srgbClr", new XAttribute("val", color)));
        XElement Font(string name, string face) => new(A + name, new XElement(A + "latin", new XAttribute("typeface", face)), new XElement(A + "ea", new XAttribute("typeface", "")), new XElement(A + "cs", new XAttribute("typeface", "")));
        static XElement Any(params (string Name, int Value)[] changes) => new(A + "schemeClr", new XAttribute("val", "phClr"), changes.Select(c => new XElement(A + c.Name, new XAttribute("val", c.Value))));
        static XElement Solid(params (string, int)[] changes) => new(A + "solidFill", Any(changes));
        static XElement Falling(XElement from, XElement to) => new(A + "gradFill", new XAttribute("rotWithShape", 1), new XElement(A + "gsLst", new XElement(A + "gs", new XAttribute("pos", 0), from), new XElement(A + "gs", new XAttribute("pos", 100000), to)),
            new XElement(A + "lin", new XAttribute("ang", 5400000), new XAttribute("scaled", 0)));
        static XElement Line(int width) => new(A + "ln", new XAttribute("w", width), new XAttribute("cap", "flat"), new XAttribute("cmpd", "sng"), new XAttribute("algn", "ctr"), Solid(), new XElement(A + "prstDash", new XAttribute("val", "solid")), new XElement(A + "miter", new XAttribute("lim", 800000)));
        static XElement Shade(int blur, int distance, int alpha) => new(A + "effectStyle", new XElement(A + "effectLst", new XElement(A + "outerShdw", new XAttribute("blurRad", blur), new XAttribute("dist", distance), new XAttribute("dir", 5400000), new XAttribute("algn", "t"),
            new XAttribute("rotWithShape", 0), new XElement(A + "srgbClr", new XAttribute("val", "000000"), new XElement(A + "alpha", new XAttribute("val", alpha))))));
        return new XElement(A + "theme", new XAttribute(XNamespace.Xmlns + "a", A.NamespaceName), new XAttribute("name", "FreeSlate"),
            new XElement(A + "themeElements",
                new XElement(A + "clrScheme", new XAttribute("name", "FreeSlate"), Colored("dk1", "1D232B"), Colored("lt1", "FFFFFF"), Colored("dk2", "1F3F60"), Colored("lt2", "EEF2F6"), Colored("accent1", "2B6CB0"), Colored("accent2", "DD7A2E"),
                    Colored("accent3", "3B8F66"), Colored("accent4", "8457B0"), Colored("accent5", "C8475A"), Colored("accent6", "3F97A8"), Colored("hlink", "1F5FA8"), Colored("folHlink", "74519A")),
                new XElement(A + "fontScheme", new XAttribute("name", "FreeSlate"), Font("majorFont", headings), Font("minorFont", font)),
                // One fill as the color is, a light one for dark letters, and one that falls off a little; thin lines; shadows that lift a shape by little and by more.
                new XElement(A + "fmtScheme", new XAttribute("name", "FreeSlate"),
                    new XElement(A + "fillStyleLst", Solid(), Falling(Any(("lumMod", 42000), ("lumOff", 58000)), Any(("lumMod", 30000), ("lumOff", 70000))), Falling(Any(("lumMod", 106000)), Any(("lumMod", 88000)))),
                    new XElement(A + "lnStyleLst", Line(6350), Line(12700), Line(19050)),
                    new XElement(A + "effectStyleLst", new XElement(A + "effectStyle", new XElement(A + "effectLst")), Shade(38100, 12700, 28000), Shade(88900, 31750, 36000)),
                    new XElement(A + "bgFillStyleLst", Solid(), Solid(("lumMod", 96000)), Falling(Any(), Any(("lumMod", 86000)))))),
            new XElement(A + "objectDefaults"), new XElement(A + "extraClrSchemeLst"));
    }
}
