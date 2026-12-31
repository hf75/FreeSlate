using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Docx;
using FreeSlate.Drawing;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Models;

namespace FreeSlate.Odf;

/// <summary>What stands beside the text or in its lines: frames of text, pictures, shapes, charts, formulas, objects.</summary>
sealed partial class OdfWords
{
    static readonly XNamespace P = Ns.P, Wp = Drawings.Wp, Wps = Drawings.Wps, Wpg = Drawings.Wpg, Pic = Drawings.Pic, Mc = Opc.MarkupCompatibility.Mc;

    const string ShapeUri = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape", GroupUri = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup", PictureUri = "http://schemas.openxmlformats.org/drawingml/2006/picture";

    /// <summary>Where a drawing stands beside the text, measured from what, in points; or how it is aligned there.</summary>
    sealed record Standing(string FromAcross, double Across, string? AlignedAcross, string FromDown, double Down, string? AlignedDown)
    {
        public bool Behind { get; init; }
        public XElement? Wrap { get; init; }

        /// <summary>How far the text keeps from it: left, top, right, bottom.</summary>
        public (double Left, double Top, double Right, double Bottom) Room { get; init; }
        public long Order { get; init; }
        public bool Overlaps { get; init; } = true;
        public bool Cell { get; init; } = true;

        /// <summary>
        /// What LibreOffice keeps it in where its paragraph would have it stand beyond (measured): "page" for the whole page, "text" for the
        /// room of the text, "free" for nothing; null for the files of Office and of this engine, where Word's own rule holds.
        /// </summary>
        public string? Stays { get; init; }

        /// <summary>
        /// What stands above the letters of its paragraph within how far down it is, where it is placed from these letters: that distance may be
        /// smaller where the paragraph stands. Null for all others and for the files of Office and of this engine.
        /// </summary>
        public double? Above { get; init; }

        /// <summary>The number of the page it stands on, for those that stand on pages rather than at paragraphs.</summary>
        public int? Page { get; init; }

        /// <summary>
        /// What LibreOffice has tables do where they meet it (measured): begin "below" it, begin right of it for one at the "left", end left of
        /// it for one at the "right"; null where they stand as if it were not there.
        /// </summary>
        public string? Tables { get; init; }

        /// <summary>The side it stands at ("l" or "r"), which a drawn shape keeps where its words make it wider or narrower (measured with LibreOffice); null where it does so round its middle.</summary>
        public string? Held { get; init; }

        /// <summary>Whether it is anchored to a letter, with which it goes to another page, and not to its paragraph (measured with LibreOffice).</summary>
        public bool Letter { get; init; }

        /// <summary>Whether it only keeps the text of a first page off its margin, for programs that do not read what the header says.</summary>
        public bool Margin { get; init; }
    }

    /// <summary>
    /// A shape or box that stands in the text of a frame: Word's boxes hold only pictures, and these in their lines (it stops at
    /// anything else), so it becomes the box's neighbour in a group.
    /// </summary>
    /// <param name="Shape">The shape as a group has it, its left and top those within the text of the frame.</param>
    /// <param name="OfFrame">Whether they are those within the frame itself, with its lines and paddings.</param>
    sealed record Lifted(XElement Shape, bool Behind, bool OfFrame = false);

    /// <summary>Such a shape before it has its place there.</summary>
    /// <param name="Below">How far the text keeps from it below.</param>
    sealed record Floater(XElement Shape, double Width, double Height, double Below, Standing? Stands);

    /// <summary>A drawing as one of a group.</summary>
    static XElement Neighbour(XElement graphic, XElement named, double width, double height)
    {
        var content = graphic.Element(A + "graphicData")!.Elements().First();
        XElement Name(XName name) => new(name, named.Attributes(), named.Elements());
        if (content.Name == Pic + "pic")
            return content;
        if (content.Name == Wps + "wsp")
        {
            content.AddFirst(Name(Wps + "cNvPr"));
            return content;
        }
        if (content.Name == Wpg + "wgp")
            return new XElement(Wpg + "grpSp", Name(Wpg + "cNvPr"), content.Elements());
        return new XElement(Wpg + "graphicFrame", Name(Wpg + "cNvPr"), new XElement(Wpg + "cNvFrPr"),
            new XElement(Wpg + "xfrm", new XElement(A + "off", new XAttribute("x", 0), new XAttribute("y", 0)), new XElement(A + "ext", new XAttribute("cx", OdfUnits.Emu(width)), new XAttribute("cy", OdfUnits.Emu(height)))), graphic);
    }

    /// <summary>Moves one of a group.</summary>
    static void Move(XElement shape, double x, double y)
    {
        foreach (var off in shape.Elements().Where(e => e.Name.LocalName is "spPr" or "grpSpPr").Elements(A + "xfrm").Concat(shape.Elements(Wpg + "xfrm")).Take(1).Elements(A + "off"))
        {
            off.SetAttributeValue("x", OdfUnits.Emu(x) + (long?)off.Attribute("x") ?? 0);
            off.SetAttributeValue("y", OdfUnits.Emu(y) + (long?)off.Attribute("y") ?? 0);
        }
    }

    /// <summary>A box or shape with what stood in its text as a group.</summary>
    XElement Together(XElement shape, double width, double height, double left, double top, List<Lifted> lifts)
    {
        foreach (var lift in lifts.Where(l => !l.OfFrame))
            Move(lift.Shape, left, top);
        var box = Box(width, height)[0];
        box.Add(new XElement(A + "chOff", new XAttribute("x", 0), new XAttribute("y", 0)), new XElement(A + "chExt", box.Element(A + "ext")!.Attributes()));
        // The group is as high as the box is with its text.
        var grows = shape.Element(Wps + "bodyPr")?.Attribute(Wml.Own + "least") != null ? new XAttribute(Wml.Own + "grows", 1) : null;
        return Graphic(GroupUri, new XElement(Wpg + "wgp", grows, new XElement(Wpg + "cNvGrpSpPr"), new XElement(Wpg + "grpSpPr", box), lifts.Where(l => l.Behind).Select(l => l.Shape),
            Neighbour(Graphic(ShapeUri, shape), new XElement(Wp + "docPr", new XAttribute("id", ++drawings + 10_000), new XAttribute("name", "Text Box")), width, height), lifts.Where(l => !l.Behind).Select(l => l.Shape)));
    }

    static XElement[] Box(double width, double height) =>
    [
        new XElement(A + "xfrm", new XElement(A + "off", new XAttribute("x", 0), new XAttribute("y", 0)), new XElement(A + "ext", new XAttribute("cx", OdfUnits.Emu(width)), new XAttribute("cy", OdfUnits.Emu(height)))),
        new XElement(A + "prstGeom", new XAttribute("prst", "rect"), new XElement(A + "avLst")),
    ];

    /// <summary>A shape without words as Word's graphic.</summary>
    static XElement Plain(XElement properties) => Graphic(ShapeUri, new XElement(Wps + "wsp", new XElement(Wps + "cNvSpPr"), properties, new XElement(Wps + "bodyPr")));

    static XElement Graphic(string uri, XElement content) => new(A + "graphic", new XElement(A + "graphicData", new XAttribute("uri", uri), content));

    XElement Anchored(string name, double width, double height, XElement graphic, Standing at) => Anchored(new XElement(Wp + "docPr", new XAttribute("id", ++drawings + 10_000), new XAttribute("name", name)), width, height, default, graphic, at);

    /// <summary>A drawing beside the text (wp:anchor).</summary>
    static XElement Anchored(XElement named, double width, double height, (double Left, double Top, double Right, double Bottom) around, XElement graphic, Standing at)
    {
        XElement Position(string name, string from, double offset, string? aligned) => new(Wp + name, new XAttribute("relativeFrom", from), name == "positionV" ? at.Above is { } above ? new XAttribute(Docx.Wml.Own + "above", Twips(above)) : null : at.Held != null ? new XAttribute(Docx.Wml.Own + "held", at.Held) : null, aligned != null ? new XElement(Wp + "align", aligned) : new XElement(Wp + "posOffset", Math.Clamp(OdfUnits.Emu(offset), int.MinValue, int.MaxValue)));
        long Room(double points) => Math.Max(0, OdfUnits.Emu(points));
        return Drawing(graphic, new XElement(Wp + "anchor", new XAttribute("distT", Room(at.Room.Top)), new XAttribute("distB", Room(at.Room.Bottom)), new XAttribute("distL", Room(at.Room.Left)), new XAttribute("distR", Room(at.Room.Right)),
            new XAttribute("simplePos", 0), new XAttribute("relativeHeight", at.Order), new XAttribute("behindDoc", at.Behind ? 1 : 0), new XAttribute("locked", 0), new XAttribute("layoutInCell", at.Cell ? 1 : 0), new XAttribute("allowOverlap", at.Overlaps ? 1 : 0), at.Stays != null ? new XAttribute(Docx.Wml.Own + "stays", at.Stays) : null, at.Letter ? new XAttribute(Docx.Wml.Own + "letter", 1) : null,
            at.Page is { } page ? new XAttribute(Docx.Wml.Own + "page", page) : null, at.Tables != null ? new XAttribute(Docx.Wml.Own + "tables", at.Tables) : null, at.Margin ? new XAttribute(Docx.Wml.Own + "margin", 1) : null,
            new XElement(Wp + "simplePos", new XAttribute("x", 0), new XAttribute("y", 0)), Position("positionH", at.FromAcross, at.Across, at.AlignedAcross), Position("positionV", at.FromDown, at.Down, at.AlignedDown),
            Extent(width, height), Around(around), at.Wrap ?? new XElement(Wp + "wrapNone"), named, new XElement(Wp + "cNvGraphicFramePr"), graphic));
    }

    /// <summary>A drawing in the line (wp:inline).</summary>
    static XElement InLine(XElement named, double width, double height, (double Left, double Top, double Right, double Bottom) around, XElement graphic) => Drawing(graphic,
        new XElement(Wp + "inline", ((string[])["distT", "distB", "distL", "distR"]).Select(d => new XAttribute(d, 0)), Extent(width, height), Around(around, true), named, new XElement(Wp + "cNvGraphicFramePr"), graphic));

    static XElement Extent(double width, double height) => new(Wp + "extent", new XAttribute("cx", Math.Max(0, OdfUnits.Emu(width))), new XAttribute("cy", Math.Max(0, OdfUnits.Emu(height))));

    /// <summary>The room round a drawing; within its line it may lie within its box (<paramref name="signed"/>).</summary>
    static XElement Around((double Left, double Top, double Right, double Bottom) around, bool signed = false)
    {
        XAttribute Side(string name, double points) => new(name, signed ? OdfUnits.Emu(points) : Math.Max(0, OdfUnits.Emu(points)));
        return new(Wp + "effectExtent", Side("l", around.Left), Side("t", around.Top), Side("r", around.Right), Side("b", around.Bottom));
    }

    /// <summary>Word's own shapes and groups are for programs that know them.</summary>
    static XElement Drawing(XElement graphic, XElement place)
    {
        var drawing = new XElement(W + "drawing", place);
        OdfPlace.Hold(drawing);
        var needs = (string?)graphic.Element(A + "graphicData")!.Attribute("uri") switch { ShapeUri => "wps", GroupUri => "wpg", _ => null };
        return needs == null ? drawing : new XElement(Mc + "AlternateContent", new XElement(Mc + "Choice", new XAttribute("Requires", needs), drawing));
    }

    // Shapes.

    static XElement Renamed(XElement element, XName name) => new(name, element.Attributes(), element.Elements());

    /// <summary>A slide's shape as Word has it.</summary>
    /// <param name="grouped">Whether it stands in a group, where it has a name of its own.</param>
    XElement? Shaped(XElement shape, bool grouped, Place place)
    {
        var named = shape.Descendants(P + "cNvPr").FirstOrDefault();
        switch (shape.Name.LocalName)
        {
            case "sp" or "cxnSp":
                var speech = shape.Element(P + "txBody");
                var body = speech?.Element(A + "bodyPr") is { } said ? Renamed(said, Wps + "bodyPr") : new XElement(Wps + "bodyPr");
                if ((double?)body.Attribute("rot") / 60000 is { } turn)
                {
                    // Word's text turns with its shape, by quarters against it, or stands level.
                    body.SetAttributeValue("rot", null);
                    // In one that is mirrored it turns the other way round, and with one turned over it stands on its head.
                    var stands = shape.Element(P + "spPr")?.Element(A + "xfrm");
                    var (flipH, flipV) = (stands.Bool("flipH") == true, stands.Bool("flipV") == true);
                    if (flipH != flipV)
                        turn = -turn;
                    var whole = turn + ((double?)stands?.Attribute("rot") ?? 0) / 60000 + (flipV ? 180 : 0);
                    static bool Near(double angle, double wanted) => Math.Abs(((angle - wanted) % 360 + 540) % 360 - 180) < 1;
                    if (Near(whole, 0) && !Near(turn, 0))
                        body.SetAttributeValue("upright", 1);
                    else if (body.Bool("upright") != true && (string?)body.Attribute("vert") is null or "horz" && (Near(turn, 90) || Near(turn, 270)))
                        body.SetAttributeValue("vert", Near(turn, 90) ? "vert" : "vert270");
                }
                var made = new XElement(Wps + "wsp", grouped && named != null ? Renamed(named, Wps + "cNvPr") : null,
                    shape.Name.LocalName == "cxnSp" ? new XElement(Wps + "cNvCnPr") : new XElement(Wps + "cNvSpPr", shape.Element(P + "nvSpPr")?.Element(P + "cNvSpPr")?.Attribute("txBox")),
                    Renamed(shape.Element(P + "spPr")!, Wps + "spPr"), speech != null ? Words(speech, shape, place) : null, body);
                Shrinks(made);
                // Word makes a shape as wide as text that does not wrap, and cuts what lies beside it.
                if (byOffice || (string?)body.Attribute("wrap") != "none" || body.Attribute(Wml.Own + "least") != null || body.Element(A + "prstTxWarp") != null || speech!.Annotation<OdfPresentation.Speech>() is not { } spoken)
                    return made;
                body.SetAttributeValue("wrap", "square");
                // For Word the words get a box that ought to be wide enough; our own layout does not break them at all.
                if (!document.Ours)
                    body.SetAttributeValue(Wml.Own + "single", 1);
                var across = shapes.Look(spoken.Shape, place.Master)[OdfNs.Draw + "textarea-horizontal-align"];
                // Those of a dimension line stand in its middle or beside it.
                if (spoken.Shape.Name == OdfNs.Draw + "measure")
                {
                    across = (string?)body.Attribute(Wml.Own + "block") switch { "l" => "left", "r" => "right", _ => "center" };
                    foreach (var paragraph in made.Descendants(W + "txbxContent").Elements(W + "p").ToList())
                    {
                        if (paragraph.Element(W + "pPr") is not { } lines)
                            paragraph.AddFirst(lines = new XElement(W + "pPr"));
                        lines.Elements().Where(e => e.Name == W + "jc" || e.Name == W + "ind").Remove();
                        lines.Add(Said("jc", across));
                        Order(lines, ParagraphOrder);
                    }
                }
                // Words that stand nowhere in particular begin, end or stand in the middle as their paragraph does.
                if (across is null or "justify")
                    across = made.Descendants(W + "txbxContent").Elements(W + "p").FirstOrDefault()?.Element(W + "pPr")?.Element(W + "jc") is { } own ? (string?)own.Attribute(W + "val") : "left";
                return Wide(made, across, grouped, named) ?? made;
            case "pic":
                return new XElement(Pic + "pic", new XElement(Pic + "nvPicPr", named != null ? Renamed(named, Pic + "cNvPr") : null, new XElement(Pic + "cNvPicPr", new XElement(A + "picLocks", new XAttribute("noChangeAspect", 1)))),
                    Renamed(shape.Element(P + "blipFill")!, Pic + "blipFill"), Renamed(shape.Element(P + "spPr")!, Pic + "spPr"));
            case "grpSp":
                var children = shape.Elements().Skip(2).Select(c => Shaped(c, true, place)).Where(c => c != null).ToList();
                return new XElement(Wpg + (grouped ? "grpSp" : "wgp"), grouped && named != null ? Renamed(named, Wpg + "cNvPr") : null, new XElement(Wpg + "cNvGrpSpPr"), Renamed(shape.Element(P + "grpSpPr")!, Wpg + "grpSpPr"), children);
            case "graphicFrame" when shape.Element(A + "graphic") is { } graphic:
                return grouped ? new XElement(Wpg + "graphicFrame", named != null ? Renamed(named, Wpg + "cNvPr") : null, new XElement(Wpg + "cNvFrPr"), Renamed(shape.Element(P + "xfrm")!, Wpg + "xfrm"), new XElement(graphic)) : new XElement(graphic);
            case "AlternateContent":
                return shape.Element(Mc + "Fallback")?.Elements().FirstOrDefault() is { } other ? Shaped(other, grouped, place) : null;
            default:
                return null;
        }
    }

    /// <summary>A shape that grows with its text but is higher than that keeps its height, where Word's would shrink to the text.</summary>
    void Shrinks(XElement shape)
    {
        if (document.Ours || shape.Element(Wps + "bodyPr") is not { } body || body.Attribute(Wml.Own + "least") == null || body.Element(A + "spAutoFit") is not { } fit)
            return;
        var size = shape.Element(Wps + "spPr")?.Element(A + "xfrm")?.Element(A + "ext");
        double Number(XElement? of, string name) => ((double?)of?.Attribute(name) ?? 0) / 12700;
        var needed = shape.Element(Wps + "txbx")?.Element(W + "txbxContent") is { } words ? Estimated([.. words.Elements()], Math.Max(5, Number(size, "cx") - Number(body, "lIns") - Number(body, "rIns"))) : 0;
        if (needed + Number(body, "tIns") + Number(body, "bIns") < Number(size, "cy") * 0.8)
            fit.ReplaceWith(new XElement(A + "noAutofit"));
    }

    /// <summary>
    /// A shape whose words do not wrap and are wider than it: the words in a box of their own over it, as a group with it. Null
    /// where they have room in it.
    /// </summary>
    /// <param name="stands">Where the words stand across the shape (draw:textarea-horizontal-align).</param>
    XElement? Wide(XElement shape, string? stands, bool grouped, XElement? named)
    {
        if (shape.Element(Wps + "txbx") is not { } words || shape.Element(Wps + "spPr") is not { } properties || properties.Element(A + "xfrm") is not { } standing || shape.Element(Wps + "bodyPr") is not { } body
            || (string?)body.Attribute("vert") is not (null or "horz"))
            return null;
        double Number(string element, string name) => ((double?)standing.Element(A + element)?.Attribute(name) ?? 0) / 12700;
        double Inset(string name) => ((double?)body.Attribute(name) ?? 0) / 12700;
        var (width, height) = (Number("ext", "cx"), Number("ext", "cy"));
        var area = Drawings.ShapeTextRect(shape, width, height);
        var (left, top) = (area.Left + Inset("lIns"), area.Top + Inset("tIns"));
        var (wide, high) = (width - left - area.Right - Inset("rIns"), height - top - area.Bottom - Inset("bIns"));
        var paragraphs = words.Descendants(W + "p").ToList();
        double Size(XElement paragraph) => Math.Max(2, paragraph.Descendants(W + "sz").Select(s => (double?)s.Attribute(W + "val") ?? 0).DefaultIfEmpty(SizeOf(standard.Text) * 2).Max() / 2);
        var longest = paragraphs.Max(p => p.Descendants(W + "t").Sum(t => t.Value.Length) * Size(p) * 0.55);
        if (longest <= wide || words.Descendants(W + "tbl").Any())
            return null;

        var room = longest * 1.1 + 8;
        var tall = Math.Max(high, Estimated([.. words.Element(W + "txbxContent")!.Elements()], room) * 1.1);
        var x = stands switch { "left" => left, "right" => left + wide - room, _ => left + (wide - room) / 2 };
        var y = (string?)body.Attribute("anchor") switch { "ctr" => top + (high - tall) / 2, "b" => top + high - tall, _ => top };
        if (paragraphs.Count == 1)
        {
            var lines = paragraphs[0].Element(W + "pPr");
            if (lines == null)
                paragraphs[0].AddFirst(lines = new XElement(W + "pPr"));
            lines.Elements(W + "jc").Remove();
            lines.Add(Said("jc", stands switch { "left" => "left", "right" => "right", _ => "center" }));
            Order(lines, ParagraphOrder);
        }

        var box = new XElement(Wps + "bodyPr", body.Attributes().Where(a => a.Name.LocalName is not ("rot" or "lIns" or "tIns" or "rIns" or "bIns")), new XAttribute("lIns", 0), new XAttribute("tIns", 0), new XAttribute("rIns", 0), new XAttribute("bIns", 0), new XElement(A + "noAutofit"));
        // Our own layout sets them in the shape itself, however wide the box is.
        if (body.Attribute(Wml.Own + "single") != null)
            box.Add(new XAttribute(Wml.Own + "insets", string.Join(' ', new[] { left - x, top - y, x + room - left - wide, y + tall - top - high }.Select(side => OdfUnits.Emu(side)))));
        words.Remove();
        XElement Name(XName name, string said) => new(name, new XAttribute("id", ++drawings + 10_000), new XAttribute("name", said));
        var both = new XElement(A + "xfrm", standing.Attribute("rot"), standing.Elements(), new XElement(A + "chOff", standing.Element(A + "off")?.Attributes()), new XElement(A + "chExt", standing.Element(A + "ext")?.Attributes()));
        standing.SetAttributeValue("rot", null);
        shape.Elements(Wps + "cNvPr").Remove();
        shape.AddFirst(Name(Wps + "cNvPr", "Shape"));
        var over = Box(room, tall);
        foreach (var off in over[0].Elements(A + "off"))
        {
            off.SetAttributeValue("x", OdfUnits.Emu(Number("off", "x") + x));
            off.SetAttributeValue("y", OdfUnits.Emu(Number("off", "y") + y));
        }
        return new XElement(Wpg + (grouped ? "grpSp" : "wgp"), grouped ? named != null ? new XElement(Wpg + "cNvPr", named.Attributes(), named.Elements()) : Name(Wpg + "cNvPr", "Group") : null, new XElement(Wpg + "cNvGrpSpPr"), new XElement(Wpg + "grpSpPr", both), shape,
            new XElement(Wps + "wsp", Name(Wps + "cNvPr", "Text"), new XElement(Wps + "cNvSpPr", new XAttribute("txBox", 1)), new XElement(Wps + "spPr", over, new XElement(A + "noFill"), new XElement(A + "ln", new XElement(A + "noFill"))), words, box));
    }

    /// <summary>The words of a shape: those of the file, or what its picture of a form's field says.</summary>
    XElement? Words(XElement body, XElement shape, Place place)
    {
        var insets = body.Element(A + "bodyPr");
        double Inset(string name) => ((double?)insets?.Attribute(name) ?? (name[0] is 'l' or 'r' ? 91440 : 45720)) / 12700;
        List<XElement> content;
        if (body.Annotation<OdfPresentation.Speech>() is { } speech)
        {
            var (source, holder) = speech;
            if (!holder.Elements().Any(e => e.Name == Text("list") || e.Name == OdfNs.Table + "table" || (e.Name == Text("p") || e.Name == Text("h")) && (e.Value.Length > 0 || e.HasElements)))
                return null;
            double Extent(string name) => ((double?)shape.Element(P + "spPr")?.Element(A + "xfrm")?.Element(A + "ext")?.Attribute(name) ?? 0) / 12700;
            var across = Extent("cx");
            var area = shape.Element(P + "spPr") is { } geometry ? Drawings.ShapeTextRect(new XElement("shape", Renamed(geometry, Wps + "spPr")), across, Extent("cy")) : default;
            across -= area.Left + area.Right;
            // A shape that holds a frame of the text has its words in the styles they name.
            var below = speech.Looks ?? (shapes.HoldsFrame(source, place.Master) ? null : shapes.Letters(source, place.Master));
            var backwards = byOffice || document.Ours ? (bool?)null : below == null && shapes.Look(source, place.Master)[Style("writing-mode")] is { } mode && (mode is "rl-tb" or "rl" || mode == "page" && place.Backwards == true);
            var story = new Story(this, new Place { Part = place.Part, Master = place.Master, Width = Math.Max(5, across - Inset("lIns") - Inset("rIns")), Hidden = place.Hidden, Framed = place.Framed + 1, Below = below, Backwards = backwards, Holders = holder.Name == OdfNs.Draw + "text-box" ? place.Holders.Push("text-box()") : place.Holders });
            story.Walk(new XElement("words", holder.Elements().Where(e => e.Name.Namespace == OdfNs.Text && e.Name.LocalName is "p" or "h" or "list" or "section" || e.Name.Namespace == OdfNs.Table)));
            story.Finish();
            content = story.Result;
            if (!byOffice && !document.Ours && !shapes.HoldsFrame(source, place.Master))
                Overlap(content);
            if (insets?.Element(A + "prstTxWarp") != null && body.Annotation<OdfLook>() is null)
                Painted(content, shapes.Look(source, place.Master), place);
        }
        else
        {
            content = [.. body.Elements(A + "p").Select(p => new XElement(W + "p", new XElement(W + "pPr", new XElement(W + "spacing", new XAttribute(W + "before", 0), new XAttribute(W + "after", 0), new XAttribute(W + "line", 240), new XAttribute(W + "lineRule", "auto")),
                    (string?)p.Element(A + "pPr")?.Attribute("algn") == "ctr" ? OdfWords.Said("jc", "center") : null),
                p.Elements(A + "r").Select(r => new XElement(W + "r", new XElement(W + "rPr", OdfWords.Said("color", (string?)r.Descendants(A + "srgbClr").FirstOrDefault()?.Attribute("val") ?? "000000"), OdfWords.Said("sz", Whole(((double?)r.Element(A + "rPr")?.Attribute("sz") ?? 1000) / 50))), Spelled((string?)r.Element(A + "t") ?? "")))))];
            if (content.All(p => p.Value.Length == 0))
                return null;
        }
        return new XElement(Wps + "txbx", new XElement(W + "txbxContent", content));
    }

    /// <summary>
    /// The distances of the paragraphs of a drawn shape, whatever the settings of the text say (measured with LibreOffice): between two
    /// the wider of theirs counts, and what the first has above it does not. A first paragraph without words is as high as its letters, whatever
    /// share of that its lines have, and so is the empty line behind its last break.
    /// </summary>
    void Overlap(List<XElement> content)
    {
        if (content is [{ } first, ..] && first.Name == W + "p" && first.Element(W + "pPr") is { } looks)
        {
            if (first.Elements(W + "r").LastOrDefault() is { } last)
            {
                if (last.Elements().LastOrDefault()?.Name == W + "br")
                    looks.SetAttributeValue(Docx.Wml.Own + "opens", 1);
            }
            else if (looks.Element(W + "spacing") is { } spacing && (string?)spacing.Attribute(W + "lineRule") is null or "auto")
            {
                spacing.SetAttributeValue(W + "line", 240);
            }
        }
        var below = (double?)null;
        foreach (var block in content)
        {
            if (block.Name != W + "p" || block.Annotation<Room>() is not var (before, after))
            {
                below = 0;
                continue;
            }
            if (below is not { } over)
            {
                if (SpacesStart && before > 0)
                    Distance([block], after: false, -before);
            }
            else if (Sums && Math.Min(over, before) is > 0 and var shared)
            {
                Distance([block], after: false, -shared);
            }
            below = after;
        }
    }

    /// <summary>The letters of a word art painted as their shape is: with its filling and line.</summary>
    void Painted(List<XElement> content, OdfLook look, Place place)
    {
        var paint = shapes.Paint(place.Part, place.Master);
        XElement Whole14(XElement element, string? name = null)
        {
            var result = new XElement(Wml.W14 + (name ?? element.Name.LocalName), element.Attributes().Select(a => new XAttribute(Wml.W14 + a.Name.LocalName, a.Value)));
            result.Add(element.Elements().Select(e => Whole14(e)));
            return result;
        }
        // Word has no pictures in letters: colors that run as the picture's do.
        var fill = look[OdfNs.Draw + "fill"] == "bitmap" && styles.Paint("fill-image", look[OdfNs.Draw + "fill-image-name"]) is { } picture ? Blend(picture) : paint.Fill(look, 100, 100, "solid");
        var line = paint.Line(look, "solid", ends: false);
        foreach (var run in content.Descendants(W + "r").ToList())
        {
            var properties = run.Element(W + "rPr");
            if (properties == null)
                run.AddFirst(properties = new XElement(W + "rPr"));
            properties.Elements().Where(e => e.Name.LocalName is "color").Remove();
            if (OdfUnits.Color(look[OdfNs.Draw + "fill-color"]) is { } color)
                properties.Add(OdfWords.Said("color", color));
            Order(properties, LetterOrder);
            if (line != null)
                properties.Add(Whole14(line, "textOutline"));
            if (fill != null && fill.Name.LocalName is "solidFill" or "gradFill" or "noFill")
                properties.Add(new XElement(Wml.W14 + "textFill", Whole14(fill)));
        }
    }

    // Where things stand.

    /// <summary>The place of a frame or shape beside the text, as its style says it.</summary>
    /// <param name="at">Its box, turned about its middle, its left and top measured from what the style names.</param>
    /// <param name="inset">What its paragraph takes at the left and right and above itself, and whether it runs from right to left.</param>
    Standing StandingOf(XElement frame, OdfLook look, OdfPlace at, Place place, string anchor, (double Left, double Right, double Before, bool Backwards) inset)
    {
        // Word leaves out how far the text keeps from its shapes, and takes an eighth of an inch at the sides again.
        double Beside(string side) => OdfUnits.Points(look[Fo("margin-" + side)]) ?? (byOffice && side is "left" or "right" ? 9 : 0);
        var room = (Left: Beside("left"), Top: Beside("top"), Right: Beside("right"), Bottom: Beside("bottom"));
        // A turned picture is placed as if it stood upright, a turned shape by the room it takes.
        var (left, top, right, bottom) = frame.Name == OdfNs.Draw + "frame" && frame.Element(OdfNs.Draw + "text-box") == null ? (at.X, at.Y, at.X + at.Width, at.Y + at.Height) : at.Bounds;
        var (width, height) = (right - left, bottom - top);
        // Turned shapes keep the box they have without the turn.
        var (moreX, moreY) = (at.X - left, at.Y - top);
        var page = PageOf(sections.Count > 0 ? sections[^1].Master : null);

        // Of one that belongs to a page the paragraph is the page there, and the text of the paragraph that of the page (measured: 153 frames).
        string Paged(string from) => anchor != "page" || byOffice || document.Ours ? from : from switch { "paragraph" or "char" or "line" => "page", _ => from.Replace("paragraph-", "page-", StringComparison.Ordinal) };
        var across = Paged(look[Style("horizontal-rel")] ?? (anchor == "page" ? "page" : anchor == "char" && (byOffice || document.Ours) ? "char" : "paragraph"));
        // One that belongs to a paragraph knows no letter it stands at (measured).
        if (anchor == "paragraph" && across == "char" && !byOffice && !document.Ours)
            across = "paragraph";
        var where = look[Style("horizontal-pos")] ?? "from-left";
        // What it is measured from, how far that lies from Word's column or page, and how wide it is. For a frame that a cell keeps in it the
        // cell is the page (measured with LibreOffice).
        var kept = place.Celled && !byOffice && !document.Ours && look[Style("flow-with-text")] == "true" && across is "page" or "page-content";
        // So it is in Word, whose places our own files keep.
        var own = place.Celled && document.Ours && look[Style("flow-with-text")] == "true";
        var (from, start, free) = across switch
        {
            "page" when own => ("page", 0.0, place.Rim.Left + place.Width + place.Rim.Right),
            "page" when kept => ("column", -place.Rim.Left, place.Rim.Left + place.Width + place.Rim.Right),
            "page-content" when kept => ("column", 0.0, place.Width),
            "page" => ("page", 0.0, page.Width),
            "page-content" => ("margin", 0.0, page.Width - page.Left - page.Right),
            "page-start-margin" => ("page", 0.0, page.Left),
            "page-end-margin" => ("page", page.Width - page.Right, page.Right),
            "char" => ("character", 0.0, 0.0),
            "paragraph-content" or "frame-content" => ("column", inset.Left, place.Width - inset.Left - inset.Right),
            "paragraph-start-margin" => ("column", 0.0, inset.Left),
            "paragraph-end-margin" => ("column", place.Width - inset.Right, inset.Right),
            _ => ("column", 0.0, place.Width),
        };
        double x;
        string? alignedX = null;
        switch (where)
        {
            case "left" or "inside":
                x = start + room.Left;
                if (where == "inside" && across is "page" or "page-content" && from != "column")
                    alignedX = "inside";
                break;
            case "right" or "outside":
                x = start + free - width - room.Right;
                if (where == "outside" && across is "page" or "page-content" && from != "column" || own && from == "page")
                    alignedX = where;
                break;
            case "center":
                x = start + (free + room.Left - room.Right - width) / 2;
                if (own && from == "page")
                    alignedX = where;
                break;
            default:
                x = inset.Backwards && free > 0 && where != "from-inside" && (anchor == "page" || document.Setting("DoNotMirrorRtlDrawObjs") != "true") ? start + free - left - width : start + left;
                break;
        }

        var down = Paged(look[OdfNs.Loext + "vertical-rel"] ?? look[Style("vertical-rel")] ?? (anchor == "page" ? "page" : anchor == "char" ? "char" : "paragraph"));
        var rests = look[Style("vertical-pos")] ?? "from-top";
        var (below, begin, high) = down switch
        {
            "page" or "page-content" when own => ("page", 0.0, 0.0),
            "page" => ("page", 0.0, page.Height),
            "page-content" => ("page", page.Top, page.Height - page.Top - page.Bottom),
            "page-content-top" => ("page", 0.0, page.Top),
            "page-content-bottom" => ("page", page.Height - page.Bottom, page.Bottom),
            "paragraph-content" or "frame-content" => ("paragraph", inset.Before, 0.0),
            "char" or "text" or "line" or "baseline" => ("line", 0.0, 0.0),
            _ => ("paragraph", 0.0, 0.0),
        };
        var y = rests switch
        {
            "top" or "inside" => begin + room.Top,
            "bottom" or "outside" => high > 0 ? begin + high - height - room.Bottom : begin + 14 - height - room.Bottom,
            "middle" => high > 0 ? begin + (high + room.Top - room.Bottom - height) / 2 : begin + 7 - height / 2,
            "below" => begin + 14 + room.Top,
            _ => begin + top,
        };

        // LibreOffice keeps what stands beside the text on the page; our own files say where it stands for Word.
        if (!byOffice && !document.Ours && Math.Abs(at.Turn) < 0.01)
        {
            // What belongs to a page itself may reach beyond its upper edge, and what is drawn there beyond the right and the lower one too.
            var (paged, drawn) = (anchor == "page", anchor == "page" && !shapes.OwnFrame(frame, place.Master) && !shapes.HoldsFrame(frame, place.Master));
            double Kept(double value, double least, double most) => Math.Max(least, drawn ? value : Math.Min(value, most));
            if (from == "page" && alignedX == null)
                x = Kept(x, 0, page.Width - width);
            else if (from is "column" or "margin" && place is { Flows: true, Celled: false } && sections.Count > 0 && sections[^1].Columns == null)
                x = Kept(x, -page.Left - place.Left, page.Width - page.Left - place.Left - width);
            if (below == "page")
                y = Kept(y, paged ? double.MinValue : 0, page.Height - height);
        }

        var wrap = look[Style("wrap")] ?? (frame.Name == OdfNs.Draw + "frame" || byOffice ? "parallel" : "run-through");
        // LibreOffice does not know the wider side by the standard's word for it, and has text on both.
        var side = wrap switch { "left" => "left", "right" => "right", "dynamic" => "largest", "biggest" when byOffice || document.Ours => "largest", _ => "bothSides" };
        // Tables keep away from the text's own frames only, those that shapes hold among them, not from what is drawn with the drawing tools.
        var holds = shapes.HoldsFrame(frame, place.Master);
        var tables = byOffice || document.Ours || !holds && !shapes.OwnFrame(frame, place.Master) ? null : (where, wrap) switch
        {
            ("left" or "right", "none") when holds => where,
            (_, "none") => holds ? null : "below",
            ("left", "parallel" or "right" or "biggest") => "left",
            ("right", "parallel" or "left" or "biggest") => "right",
            // A frame that is a table that goes over pages counts as one at the left where there is more room right of it.
            ("from-left", "parallel" or "right" or "biggest") when Floating(frame, place) != null && from == "column" && place.Width - x - width > x => "left",
            _ => null,
        };
        if (wrap == "dynamic" && !byOffice && !document.Ours && from is "column" or "margin" or "page")
        {
            // LibreOffice's best way round: a side takes text from two centimeters on, and of a frame wider than one and a half only the wider side does.
            var edge = from == "page" ? page.Left + place.Left : 0;
            var (before, after) = (x - room.Left - edge, edge + place.Width - x - width - room.Right);
            var least = document.Setting("SurroundTextWrapSmall") == "true" ? 15 : 56.7;
            if (width + room.Left + room.Right > 42.5)
                (before, after) = before < after - 0.1 ? (0.0, after) : (before, 0.0);
            (before, after) = (before < least ? 0 : before, after < least ? 0 : after);
            (wrap, side) = before > 0 ? (wrap, after > 0 ? "bothSides" : "left") : after > 0 ? (wrap, "right") : ("none", side);
        }
        XElement? around = wrap switch { "none" => new XElement(Wp + "wrapTopAndBottom"), "run-through" => null, _ => new XElement(Wp + "wrapSquare", new XAttribute("wrapText", side)) };
        if (around?.Name.LocalName == "wrapSquare" && look[Style("wrap-contour")] == "true" && (Contour(frame, at) ?? Silhouette(frame, at, place)) is { } outline)
            around = new XElement(Wp + (look[Style("wrap-contour-mode")] == "full" ? "wrapThrough" : "wrapTight"), new XAttribute("wrapText", side), outline);
        var order = OdfUnits.Whole((string?)frame.Attribute(OdfNs.Draw + "z-index")) ?? drawings;
        return new Standing(from, x + moreX, alignedX, below, y + moreY, own && below == "page" ? rests switch { "bottom" => rests, "middle" => "center", _ => null } : null)
        {
            Wrap = around, Room = room, Behind = wrap == "run-through" && look[Style("run-through")] == "background", Order = order >= 1 << 24 ? order : 251658240 + 1024L * Math.Clamp(order, 0, 1_000_000),
            Stays = byOffice || document.Ours ? null
                : Math.Abs(at.Turn) > 0.01 || frame.Name != OdfNs.Draw + "frame" && document.Setting("DoNotCaptureDrawObjsOnPage") == "true"
                    || wrap == "run-through" && document.Setting("DisableOffPagePositioning") == "true" ? "free"
                : look[Style("flow-with-text")] == "true" ? "text" : "page",
            Tables = tables, Page = byOffice || document.Ours || !OfPage(frame) ? null : Math.Max(1, OdfUnits.Whole((string?)frame.Attribute(Text("anchor-page-number"))) ?? 1),
            Overlaps = look[OdfNs.Loext + "allow-overlap"] != "false", Letter = !byOffice && !document.Ours && anchor == "char",
            Above = !byOffice && !document.Ours && down is "paragraph-content" or "frame-content" ? inset.Before : null,
            Held = byOffice || document.Ours || own ? null : where switch { "left" or "inside" => "l", "right" or "outside" => "r", _ => null },
            Cell = !place.Celled || (byOffice || document.Ours ? look[Style("flow-with-text")] != "false" || from is not ("page" or "margin") : look[Style("flow-with-text")] == "true"),
        };
    }

    /// <summary>Whether a drawing stands on a page of the text rather than at a paragraph, before all of which it then is in the file.</summary>
    static bool OfPage(XElement drawing) => (string?)drawing.Attribute(Text("anchor-type")) == "page" && drawing.Parent?.Name == OdfNs.Office + "text";

    /// <summary>
    /// Whether one of the text's own frames says nothing of what holds it: then it stands as a letter in its line, whatever its style says of that, a
    /// shape at its paragraph (measured with LibreOffice).
    /// </summary>
    bool Unsaid(XElement frame, Place place) =>
        !byOffice && !document.Ours && frame.Attribute(Text("anchor-type")) == null && frame.Parent?.Name != OdfNs.Office + "text" && shapes.OwnFrame(frame, place.Master);

    /// <summary>
    /// The table a frame is there for alone, so that it stands beside the text and may still run over pages: so LibreOffice has the
    /// tables that float in Word. Null for all other frames.
    /// </summary>
    static XElement? Floating(XElement frame, Place place) =>
        (string?)frame.Attribute(OdfNs.Loext + "may-break-between-pages") == "true" && place.Framed == 0 && place.Part is not (Footnotes or Endnotes or Comments)
        && frame.Element(OdfNs.Draw + "text-box") is { } box && box.Elements().ToList() is [var only] && only.Name == OdfNs.Table + "table" ? only : null;

    /// <summary>
    /// What Word says of the frame paragraphs of its text stand in (w:framePr), which our own files keep beside the box these became for other programs: read
    /// again they are such paragraphs before the one the box belongs to. Null for all other frames.
    /// </summary>
    XElement? Framing(XElement frame, Place place) =>
        document.Ours && place.Framed == 0 && !place.Celled && frame.Element(OdfNs.Draw + "text-box") != null ? Kept(frame, "framePr") : null;

    /// <summary>What a frame of our own files keeps of the place Word gave it, as the element it was there.</summary>
    static XElement? Kept(XElement frame, string name)
    {
        if ((string?)frame.Attribute(W + name) is not { Length: > 0 } said)
            return null;
        var parts = said.Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(part => part.Split('=', 2)).Where(part => part.Length == 2 && part[0].Length > 0 && part[0].All(char.IsAsciiLetter)).DistinctBy(part => part[0]);
        return new XElement(W + name, frame.Attributes(OdfMarks.Number), parts.Select(part => new XAttribute(W + part[0], part[1])));
    }

    /// <summary>Where such a table stands (w:tblpPr), and that no other may stand over it.</summary>
    List<XElement> Floats(XElement frame, Place place, (double Left, double Right, double Before, bool Backwards) inset)
    {
        var look = shapes.Look(frame, place.Master);
        var result = new List<XElement>();
        if (look[OdfNs.Loext + "allow-overlap"] == "false")
            result.Add(Said("tblOverlap", "never"));
        if (document.Ours && Kept(frame, "tblpPr") is { } kept)
            return [kept, .. result];
        var stands = StandingOf(frame, look, OdfPlace.Of(frame), place, "paragraph", inset);
        return [new XElement(W + "tblpPr", frame.Attributes(OdfMarks.Number), stands.Tables != null ? new XAttribute(Docx.Wml.Own + "tables", stands.Tables) : null, new XAttribute(W + "leftFromText", Twips(stands.Room.Left)), new XAttribute(W + "rightFromText", Twips(stands.Room.Right)), new XAttribute(W + "topFromText", Twips(stands.Room.Top)),
            new XAttribute(W + "bottomFromText", Twips(stands.Room.Bottom)), new XAttribute(W + "vertAnchor", stands.FromDown == "page" ? "page" : "text"), new XAttribute(W + "horzAnchor", stands.FromAcross is "page" or "margin" ? stands.FromAcross : "text"),
            new XAttribute(W + "tblpX", Twips(stands.Across)),
            // Before Word 2013 a table right at the top of the page stood with the text.
            new XAttribute(W + "tblpY", older && stands.FromDown == "page" && Math.Abs(stands.Down) < 0.05 ? "1" : Twips(stands.Down))), .. result];
    }

    /// <summary>The outline of a drawn shape itself, as far as it is seen from the left and the right.</summary>
    XElement? Silhouette(XElement frame, OdfPlace at, Place place)
    {
        if (frame.Name.LocalName is "frame" or "g" || at.Width <= 0 || at.Height <= 0 || shapes.Shapes(frame, place.Part, place.Master, null).FirstOrDefault() is not { } shape)
            return null;
        var properties = shape.Element(P + "spPr");
        var geometry = properties?.Element(A + "custGeom") is { } own ? GeometryDefinition.Parse(own)
            : (string?)properties?.Element(A + "prstGeom")?.Attribute("prst") is { } preset && preset != "rect" ? PresetGeometries.Get(preset) : null;
        if (geometry == null)
            return null;
        var adjusted = properties!.Element(A + "prstGeom")?.Element(A + "avLst")?.Elements(A + "gd").Select(g => new Guide((string?)g.Attribute("name") ?? "", (string?)g.Attribute("fmla") ?? "")).ToList();
        const int bands = 24;
        var (lefts, rights) = (Enumerable.Repeat(double.MaxValue, bands + 1).ToArray(), Enumerable.Repeat(double.MinValue, bands + 1).ToArray());
        var (width, height) = (at.Width * 96 / 72, at.Height * 96 / 72);
        void Seen(double x1, double y1, double x2, double y2)
        {
            for (var k = 0; k <= bands; k++)
            {
                var y = height * k / bands;
                if (y < Math.Min(y1, y2) - 0.01 || y > Math.Max(y1, y2) + 0.01)
                    continue;
                foreach (var x in Math.Abs(y2 - y1) < 0.02 ? [x1, x2] : new[] { x1 + (x2 - x1) * Math.Clamp((y - y1) / (y2 - y1), 0, 1) })
                    (lefts[k], rights[k]) = (Math.Min(lefts[k], x), Math.Max(rights[k], x));
            }
        }
        foreach (var path in GeometryEvaluator.Evaluate(geometry, at.Width * 12700, at.Height * 12700, adjusted).Paths)
        {
            var (x, y, startX, startY) = (0.0, 0.0, 0.0, 0.0);
            foreach (var (command, v) in path.Segments.Select(s => (s.Command, s.Values)))
            {
                if (command == 'M')
                    (startX, startY) = (v[0], v[1]);
                else if (command == 'Z')
                    Seen(x, y, startX, startY);
                else if (command is 'C' or 'Q')
                {
                    var (lastX, lastY) = (x, y);
                    for (var i = 1; i <= 12; i++)
                    {
                        var (t, u) = (i / 12.0, 1 - i / 12.0);
                        var (nextX, nextY) = command == 'C' ? (u * u * u * x + 3 * u * u * t * v[0] + 3 * u * t * t * v[2] + t * t * t * v[4], u * u * u * y + 3 * u * u * t * v[1] + 3 * u * t * t * v[3] + t * t * t * v[5])
                            : (u * u * x + 2 * u * t * v[0] + t * t * v[2], u * u * y + 2 * u * t * v[1] + t * t * v[3]);
                        Seen(lastX, lastY, nextX, nextY);
                        (lastX, lastY) = (nextX, nextY);
                    }
                }
                else if (command == 'A')
                {
                    var last = (X: x, Y: y);
                    foreach (var (c1, c2, p) in Metafiles.PathBuilder.ArcTo(last, v[0], v[1], v[3] != 0, v[4] != 0, (v[5], v[6])))
                    {
                        var from = last;
                        for (var i = 1; i <= 12; i++)
                        {
                            var (t, u) = (i / 12.0, 1 - i / 12.0);
                            var next = (X: u * u * u * from.X + 3 * u * u * t * c1.X + 3 * u * t * t * c2.X + t * t * t * p.X, Y: u * u * u * from.Y + 3 * u * u * t * c1.Y + 3 * u * t * t * c2.Y + t * t * t * p.Y);
                            Seen(last.X, last.Y, next.X, next.Y);
                            last = next;
                        }
                    }
                }
                else if (v.Length >= 2)
                    Seen(x, y, v[^2], v[^1]);
                (x, y) = command == 'Z' ? (startX, startY) : v.Length >= 2 ? (v[^2], v[^1]) : (x, y);
            }
        }
        var seen = Enumerable.Range(0, bands + 1).Where(k => lefts[k] <= rights[k]).ToList();
        if (seen.Count < 2)
            return null;
        XElement Point(string name, double x, int k) => new(Wp + name, new XAttribute("x", (long)Math.Round(x / width * 21600)), new XAttribute("y", 21600L * k / bands));
        return new XElement(Wp + "wrapPolygon", new XAttribute("edited", 0), Point("start", lefts[seen[0]], seen[0]), seen.Skip(1).Select(k => Point("lineTo", lefts[k], k)), Enumerable.Reverse(seen).Select(k => Point("lineTo", rights[k], k)), Point("lineTo", lefts[seen[0]], seen[0]));
    }

    /// <summary>The outline the text keeps to, as Word has it: in shares of the drawing (21600).</summary>
    XElement? Contour(XElement frame, OdfPlace at)
    {
        XElement Point(string name, (long X, long Y) p) => new(Wp + name, new XAttribute("x", p.X), new XAttribute("y", p.Y));
        XElement Outline(List<(long X, long Y)> shares) => new(Wp + "wrapPolygon", new XAttribute("edited", 1), Point("start", shares[0]), shares.Skip(1).Select(p => Point("lineTo", p)), Point("lineTo", shares[0]));
        if (document.Ours && OdfPath.Points((string?)frame.Attribute(W + "wrapPolygon")) is { Count: > 2 } kept)
            return Outline([.. kept.Select(p => ((long)Math.Round(p.X), (long)Math.Round(p.Y)))]);
        if (frame.Elements().FirstOrDefault(e => e.Name.Namespace == OdfNs.Draw && e.Name.LocalName is "contour-polygon" or "contour-path") is not { } contour || at.Width <= 0 || at.Height <= 0)
            return null;
        List<(double X, double Y)> points;
        if (contour.Name.LocalName == "contour-polygon")
            points = OdfPath.Points((string?)contour.Attribute(OdfNs.Draw + "points"));
        else
        {
            points = [];
            foreach (var part in OdfPath.Svg((string?)contour.Attribute(OdfNs.Svg + "d") ?? "").Parts)
                points.AddRange(part.Steps.Where(s => s.Points.Length > 1).Select(s => (s.Points[^2], s.Points[^1])));
        }
        var box = ((string?)contour.Attribute(OdfNs.Svg + "viewBox") ?? "").Split([' ', ','], StringSplitOptions.RemoveEmptyEntries).Select(b => OdfUnits.Number(b) ?? 0).ToArray();
        if (box.Length != 4 || box[2] <= 0 || box[3] <= 0 || points.Count < 3)
            return null;
        (long X, long Y) Share((double X, double Y) p) => ((long)Math.Round((p.X - box[0]) / box[2] * 21600), (long)Math.Round((p.Y - box[1]) / box[3] * 21600));
        return Outline([.. points.Select(Share)]);
    }

    /// <summary>How far a turned drawing reaches beyond its box.</summary>
    static (double Left, double Top, double Right, double Bottom) Beyond(OdfPlace at)
    {
        var (left, top, right, bottom) = at.Bounds;
        return at.Turn == 0 ? default : (Math.Max(0, at.X - left), Math.Max(0, at.Y - top), Math.Max(0, right - at.X - at.Width), Math.Max(0, bottom - at.Y - at.Height));
    }

    /// <summary>How far an object in the line stands over the baseline with its foot.</summary>
    /// <param name="Points">So many points; about so many, where it goes by the letters.</param>
    /// <param name="At">What of the letters in its line it stands at: "top", "middle" or "bottom"; null for the baseline.</param>
    /// <param name="Sinks">The share of its height, <paramref name="Height"/>, that is taken off already.</param>
    readonly record struct Rise(double Points, string? At, double Sinks = 0, double Height = 0);

    /// <summary>
    /// How far an object in the line stands over the baseline. Files of programs but Office go by the letters where they name the text or
    /// the line only, at their foot with "below" whatever they name, and an object of theirs that says neither how it stands nor names the
    /// baseline, the text or the line stands by its distance where it has a common style, on the line where it has none, as a drawn shape
    /// does (measured with LibreOffice: pictures, frames and shapes at 192 places, and 48 without a style).
    /// </summary>
    Rise Raise(XElement frame, OdfLook look, double height, double size, bool master)
    {
        var y = OdfUnits.Points((string?)frame.Attribute(OdfNs.Svg + "y")) ?? 0;
        var (to, how) = (look[Style("vertical-rel")] ?? "baseline", look[Style("vertical-pos")] ?? "top");
        var letters = to is "text" or "line" || (byOffice || document.Ours) && to is "char" or "paragraph" or "paragraph-content";
        string? at = null;
        if (!byOffice && !document.Ours)
        {
            if (look[Style("vertical-pos")] == null && frame.Name == OdfNs.Draw + "frame" && !letters && look[Style("vertical-rel")] != "baseline" && shapes.Founded(frame, master))
                how = "from-top";
            (letters, how) = how == "below" ? (true, "bottom") : (letters, how);
            at = !letters || how == "from-top" ? null : how is "middle" or "bottom" ? how : "top";
        }
        return new(how switch
        {
            "from-top" => -(y + height),
            "middle" => -height / 2 + (letters ? size * 0.3 : 0),
            "bottom" => letters ? -size * 0.22 : -height,
            _ => letters ? size * 0.9 - height : 0,
        }, at, letters && how != "from-top" ? 0 : how switch { "from-top" or "bottom" => 1, "middle" => 0.5, _ => 0 }, height);
    }

    // Frames.

    readonly Dictionary<string, (int Chain, int Place)> chains = new(StringComparer.Ordinal);
    bool chained;

    /// <summary>Which frame of a row of frames that one text runs through this is; null for one by itself.</summary>
    (int Chain, int Place)? Chain(XElement frame)
    {
        if (!chained)
        {
            chained = true;
            var next = document.Body.Descendants(OdfNs.Draw + "text-box").Select(b => (From: (string?)b.Parent?.Attribute(OdfNs.Draw + "name"), To: (string?)b.Attribute(OdfNs.Draw + "chain-next-name"))).Where(b => b.From != null && b.To != null).DistinctBy(b => b.From).ToDictionary(b => b.From!, b => b.To!, StringComparer.Ordinal);
            var number = 0;
            foreach (var begin in next.Keys.Where(k => !next.ContainsValue(k)).ToList())
            {
                number++;
                var at = 0;
                for (var name = begin; name != null && chains.TryAdd(name, (number, at++)); name = next.GetValueOrDefault(name))
                {
                }
            }
        }
        return (string?)frame.Attribute(OdfNs.Draw + "name") is { } own && chains.TryGetValue(own, out var chain) ? chain : null;
    }

    /// <summary>A frame of text as a text box: its lines and paddings lie within its size, which Word's do not.</summary>
    (XElement Graphic, double Width, double Height, double Inside)? TextFrame(XElement frame, XElement box, OdfLook look, Place place)
    {
        double? Size(XElement element, XName name, double whole) => (string?)element.Attribute(name) is { } said ? OdfUnits.IsPercent(said) ? whole * OdfUnits.Percent(said) : OdfUnits.Points(said) : null;
        var at = Sized(frame, look, OdfPlace.Of(frame), place);
        var (edges, page) = (new[] { "left", "top", "right", "bottom" }.Select(s => EdgeOf(look, s)).ToArray(), PageOf(sections.Count > 0 ? sections[^1].Master : null));
        var least = Size(box, Fo("min-height"), byOffice ? page.Height : page.Height - page.Top - page.Bottom);
        var slim = at.Width > 0 ? null : Size(box, Fo("min-width"), place.Width);
        // A height that goes with the width is the least where it says so; a frame that says no height at all is as high as its text.
        if (!byOffice && (at.Height <= 0 || (string?)frame.Attribute(Style("rel-height")) == "scale-min"))
            least = Math.Max(least ?? 0, at.Height);
        var shade = Shade(frame, look);
        (least, slim) = (least - shade.Top - shade.Bottom, slim - shade.Left - shade.Right);
        var width = Math.Max(1, at.Width > 0 ? at.Width - shade.Left - shade.Right : slim ?? 100);
        var height = Math.Max(1, at.Height > 0 ? at.Height - shade.Top - shade.Bottom : least ?? 20);
        if (least is { } low && low > height)
            height = low;
        double Padded(string side) => side == "bottom" && document.Ours && OdfUnits.Whole(look[W + "after"]) is { } rest ? Math.Max(0, Padding(look, side) - rest / 20.0) : Padding(look, side);
        double Thick(int side) => edges[side]?.Width ?? 0;
        // Office's own lines run along the edge of the box, and the paddings begin there.
        double Inner(string side, int at) => Padded(side) + (byOffice ? 0 : Thick(at));
        // What the frame does not say itself, the paragraphs of its style may say (measured with LibreOffice).
        var direction = (look[OdfNs.Loext + "writing-mode"] ?? look[Style("writing-mode")] ?? (byOffice ? null : shapes.Runs(frame, place.Master))) switch
        {
            "tb-rl" or "tb" => "eaVert", "tb-lr" => "mongolianVert", "bt-lr" or "sideways-lr" => "vert270", "tb-rl90" or "sideways-rl" => "vert", _ => "horz",
        };
        var paddings = OdfShapeWriter.Sides(byOffice ? null : direction, apart: true);
        string Side(string inset) => inset == paddings.Left ? "left" : inset == paddings.Top ? "top" : inset == paddings.Right ? "right" : "bottom";
        var insets = (Left: Inner(Side("lIns"), 0), Top: Inner(Side("tIns"), 1), Right: Inner(Side("rIns"), 2), Bottom: Inner(Side("bIns"), 3));
        // Word's paddings begin at the inner edge of the shape's line, whether it is drawn round it or not.
        var beyond = byOffice ? 0 : (edges.FirstOrDefault(e => e != null)?.Width ?? 0) / 2;
        var room = Math.Max(5, width - insets.Left - insets.Right);

        List<Lifted> lifts = [];
        var story = new Story(this, new Place { Part = place.Part, Master = place.Master, Width = room, Hidden = place.Hidden, Framed = place.Framed + 1, Lifts = lifts, Backwards = byOffice || document.Ours ? null : Runs(look) ?? place.Backwards, Holders = place.Holders.Push("text-box()") });
        story.Walk(box);
        story.Finish();

        // One line all round is the shape's own, drawn on its edge; others are painted as a path.
        var line = edges.FirstOrDefault(e => e != null);
        var same = edges.All(e => e != null && e == line);
        var half = same && !byOffice ? line!.Value.Width / 2 : 0;
        var (across, down) = (Math.Max(1, width - 2 * half), Math.Max(1, height - 2 * half));
        var paint = shapes.Paint(place.Part, place.Master);
        XElement[] geometry = Box(across, down);
        if (line != null && !same)
        {
            var path = new OdfPath();
            path.Current.NoStroke = true;
            path.Move(0, 0);
            path.Line(across, 0);
            path.Line(across, down);
            path.Line(0, down);
            path.Close();
            path.Next();
            path.Current.NoFill = true;
            var (l, t, r, b) = (Thick(0) / 2, Thick(1) / 2, across - Thick(2) / 2, down - Thick(3) / 2);
            foreach (var (edge, x1, y1, x2, y2) in new[] { (edges[0], l, 0.0, l, down), (edges[1], 0.0, t, across, t), (edges[2], r, 0.0, r, down), (edges[3], 0.0, b, across, b) })
            {
                if (edge == null)
                    continue;
                path.Move(x1, y1);
                path.Line(x2, y2);
            }
            var drawn = path.Custom(across, down, (x, y) => (x, y));
            geometry = [geometry[0], drawn];
        }
        var fill = Backing(look, across, down, paint);
        var properties = new XElement(Wps + "spPr", geometry, fill, line is { } drawnLine ? drawnLine.Line() : new XElement(A + "ln", new XElement(A + "noFill")), Shadow(look) ?? paint.Effects(look));

        var chain = Chain(frame);
        var upright = direction != "horz";
        var grows = least != null || slim != null;
        // A box lower than it is said to be at least stays as high as that; Word's own shrink to their text.
        var fits = document.Ours && (string?)box.Attribute(W + "hRule") == "auto";
        var tall = grows && (chain == null) && (fits || slim != null || Estimated(story.Result, room) + insets.Top + insets.Bottom > height * 0.8);
        long Inset(double inset) => OdfUnits.Emu(inset - half - beyond);
        var columns = look.Child(Style("columns"));
        var count = OdfUnits.Whole((string?)columns?.Attribute(Fo("column-count"))) ?? 1;
        var body = new XElement(Wps + "bodyPr", new XAttribute("rot", 0), new XAttribute("vert", direction),
            new XAttribute("wrap", slim != null ? "none" : "square"), new XAttribute("lIns", Inset(insets.Left)), new XAttribute("tIns", Inset(insets.Top)), new XAttribute("rIns", Inset(insets.Right)), new XAttribute("bIns", Inset(insets.Bottom)),
            grows && chain == null && !byOffice && !upright && !fits ? new XAttribute(Wml.Own + "least", OdfUnits.Emu(Math.Max(0, (least ?? 0) - 2 * half))) : null,
            slim != null && !byOffice && !fits ? new XAttribute(Wml.Own + "leastWidth", OdfUnits.Emu(Math.Max(0, slim.Value - 2 * half))) : null,
            count > 1 ? new XAttribute("numCol", Math.Min(count, 16)) : null, count > 1 ? new XAttribute("spcCol", OdfUnits.Emu(OdfUnits.Points((string?)columns!.Attribute(Fo("column-gap"))) ?? 0)) : null,
            count > 1 ? new XAttribute(Wml.Own + "columns", Math.Min(count, 16)) : null, count > 1 ? new XAttribute(Wml.Own + "gap", OdfUnits.Emu(OdfUnits.Points((string?)columns!.Attribute(Fo("column-gap"))) ?? 0)) : null,
            new XAttribute("anchor", look[OdfNs.Draw + "textarea-vertical-align"] switch { "middle" => "ctr", "bottom" => "b", _ => "t" }), new XAttribute("anchorCtr", 0), new XElement(A + (tall ? "spAutoFit" : "noAutofit")));
        XElement words = chain is { Place: > 0 } later ? new XElement(Wps + "linkedTxbx", new XAttribute("id", later.Chain), new XAttribute("seq", later.Place))
            : new XElement(Wps + "txbx", chain is { } own ? new XAttribute("id", own.Chain) : null, new XElement(W + "txbxContent", story.Result));
        var shape = new XElement(Wps + "wsp", new XElement(Wps + "cNvSpPr", new XAttribute("txBox", 1)), properties, words, body);
        var over = (string?)body.Attribute("anchor") is "ctr" or "b" ? Math.Max(0, height - insets.Top - insets.Bottom - Estimated(story.Result, room)) / ((string?)body.Attribute("anchor") == "b" ? 1 : 2) : 0;
        return (lifts.Count > 0 ? Together(shape, across, down, insets.Left - half, insets.Top - half + over, lifts) : Graphic(ShapeUri, shape), across, down, half);
    }

    /// <summary>
    /// A frame's place with the size it has where that is said as a share of what stands around it (measured with LibreOffice): of the
    /// width of the text it stands in and of the height of the page's text, or of the page; "scale" keeps to the other of the two.
    /// </summary>
    OdfPlace Sized(XElement frame, OdfLook look, OdfPlace at, Place place)
    {
        var (across, down) = ((string?)frame.Attribute(Style("rel-width")), (string?)frame.Attribute(Style("rel-height")));
        if (across == null && down == null)
            return at;
        var page = PageOf(sections.Count > 0 ? sections[^1].Master : null);
        double? Share(string? said, bool wide) => OdfUnits.IsPercent(said) && OdfUnits.Percent(said) is > 0 and var share
            ? share * (look[OdfNs.Loext + (wide ? "rel-width-rel" : "rel-height-rel")] == "page" ? wide ? page.Width : page.Height : wide ? place.Width : page.Height - page.Top - page.Bottom) : null;
        var (width, height) = (byOffice && at.Width > 0 ? null : Share(across, true), byOffice ? null : Share(down, false));
        if (across == "scale" && height != null && at is { Width: > 0, Height: > 0 })
            width = at.Width * height / at.Height;
        if (down is "scale" or "scale-min" && width != null && at is { Width: > 0, Height: > 0 })
            height = at.Height * width / at.Width;
        return at with { Width = width ?? at.Width, Height = height ?? at.Height };
    }

    /// <summary>About how high a text gets, in points: its letters half as wide as high, its lines a bit higher than they.</summary>
    double Estimated(List<XElement> content, double width)
    {
        var result = 0.0;
        // Boxes within it take no room.
        static XElement? Box(XElement element) => element.Ancestors(W + "txbxContent").FirstOrDefault();
        foreach (var block in content)
        {
            foreach (var paragraph in block.DescendantsAndSelf(W + "p").Where(p => Box(p) == Box(block)))
            {
                var size = Math.Max(2, paragraph.Descendants(W + "sz").Select(s => (double?)s.Attribute(W + "val") ?? 0).DefaultIfEmpty(SizeOf(standard.Text) * 2).Max() / 2);
                var letters = paragraph.Descendants(W + "t").Sum(t => t.Value.Length);
                result += Math.Ceiling(Math.Max(1, letters * size * 0.45 / width)) * size * 1.15 + paragraph.Descendants(Wp + "inline").Sum(i => ((double?)i.Element(Wp + "extent")?.Attribute("cy") ?? 0) / 12700);
                if (paragraph.Annotation<Room>() is var (before, after))
                    result += before + after;
            }
        }
        return result;
    }

    /// <summary>The shadow of a frame ("#808080 0.18cm 0.18cm"); null for none.</summary>
    XElement? Shadow(OdfLook look)
    {
        if (look[Style("shadow")] is not { } said || said == "none")
            return null;
        var words = said.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        var far = words.Select(w => OdfUnits.Points(w)).Where(p => p != null).Select(p => p!.Value).ToList();
        if (far.Count < 2 || far[0] == 0 && far[1] == 0)
            return null;
        if (!byOffice && !document.Ours && Cast(said) is var (across, down, _))
            far = [across, down];
        var angle = Math.Atan2(far[1], far[0]) * 180 / Math.PI;
        return new XElement(A + "effectLst", new XElement(A + "outerShdw", new XAttribute("blurRad", far.Count > 2 ? Math.Max(0, OdfUnits.Emu(far[2])) : 0), new XAttribute("dist", OdfUnits.Emu(Math.Sqrt(far[0] * far[0] + far[1] * far[1]))), new XAttribute("dir", (long)Math.Round((angle + 360) % 360 * 60000)),
            new XAttribute("algn", "tl"), new XAttribute("rotWithShape", 0), OdfPaint.Color(words.Select(OdfUnits.Color).FirstOrDefault(c => c != null) ?? "808080")));
    }

    /// <summary>
    /// What the shadow of a frame takes of its box at the sides it falls to: LibreOffice has it lie within the size the frame says, with the lines, the ground and the words beside it, and never
    /// clear (measured). Word's lies outside of the box, as does that in files of our own that do not say otherwise (see <see cref="Spared"/>).
    /// </summary>
    (double Left, double Top, double Right, double Bottom) Shade(XElement frame, OdfLook look) =>
        byOffice || document.Ours && Spared(frame) == null || Cast(look) is not var (x, y, _) ? default : (Math.Max(0, -x), Math.Max(0, -y), Math.Max(0, x), Math.Max(0, y));

    /// <summary>What our own files do not say again of the room round a frame or shape, as its shadow takes it in LibreOffice; null where nothing is said of that.</summary>
    static (double Left, double Top, double Right, double Bottom)? Spared(XElement frame) =>
        ((string?)frame.Attribute(W + "shadow"))?.Split(' ').Select(p => OdfUnits.Points(p) ?? 0).ToArray() is [var l, var t, var r, var b] ? (l, t, r, b) : null;

    /// <summary>Hands the number of a frame on to what shows it.</summary>
    static void Hand(XElement frame, XElement shown)
    {
        while (frame.Name == OdfNs.Draw + "a" && frame.Elements().FirstOrDefault(e => e.Name.Namespace == OdfNs.Draw || e.Name.Namespace == OdfNs.Dr3d) is { } inner)
            frame = inner;
        OdfMarks.Hand(frame, shown.DescendantsAndSelf().FirstOrDefault(e => e.Name == Wp + "anchor" || e.Name == Wp + "inline") ?? shown);
    }

    XElement? Drawing(XElement frame, Place place, Tone? tone, bool standing) => Drawn(frame, place, tone, standing ? "page" : null, default)?.Content;

    /// <summary>A frame, picture, shape or object as what stands in a run, and how far the run is raised for it.</summary>
    /// <param name="anchor">What it stands at, where the frame does not say it itself.</param>
    /// <param name="inset">What its paragraph takes at the left and right and above itself.</param>
    (XElement Content, Rise Raise)? Drawn(XElement frame, Place place, Tone? tone, string? anchor, (double Left, double Right, double Before, bool Backwards) inset)
    {
        var made = Shown(frame, place, tone, anchor, inset);
        if (made is var (content, _))
            Hand(frame, content);
        return made;
    }

    (XElement Content, Rise Raise)? Shown(XElement frame, Place place, Tone? tone, string? anchor, (double Left, double Right, double Before, bool Backwards) inset)
    {
        string? link = null;
        while (frame.Name == OdfNs.Draw + "a")
        {
            link = (string?)frame.Attribute(OdfNs.XLink + "href");
            if (frame.Elements().FirstOrDefault(e => e.Name.Namespace == OdfNs.Draw || e.Name.Namespace == OdfNs.Dr3d) is not { } inner)
                return null;
            frame = inner;
        }
        var look = Backed(shapes.Look(frame, place.Master), frame, place.Master);
        var at = Sized(frame, look, PlaceOf(frame, place.Master), place);
        anchor = (string?)frame.Attribute(Text("anchor-type")) ?? (Unsaid(frame, place) ? "as-char" : null) ?? look[Text("anchor-type")] ?? anchor ?? (place.Framed > 0 && frame.Attribute(OdfNs.Svg + "x") == null ? "as-char" : "paragraph");
        // It stands on a page or at a paragraph that runs from the right or from the left, and so do its words where nothing is said of them (measured with LibreOffice).
        if (!byOffice && !document.Ours)
        {
            if (anchor == "page")
                inset.Backwards = backwards;
            place = place with { Backwards = inset.Backwards };
        }
        // Notes have only what stands in their lines, and so have pictures in the text of frames.
        var stood = anchor == "as-char";
        var framed = place.Framed > 0 && !stood && (Shows(frame) == "image" && look[Style("wrap")] != "run-through" || Shows(frame) is "object" or "object-ole" && !Charted(frame));
        var inline = stood || framed || place.Part is Footnotes or Endnotes or Comments;
        XElement Leads(string to) => new(A + "hlinkClick", new XAttribute(R + "id", parts.Relate(place.Part, "hyperlink", Aim(to) is var (name, kind) ? "#" + MarkName(kind.Length == 0 ? name : to) : to.StartsWith("../", StringComparison.Ordinal) ? to[3..] : to, external: true)));
        var click = link is { Length: > 0 } ? Leads(link) : null;
        XElement Named(string usual)
        {
            var said = shapes.Named(frame, place.Part, place.Master, usual, click, Leads);
            var result = new XElement(Wp + "docPr", said.Attributes(), said.Elements());
            // What is not to be printed is seen on a screen, but not on pages.
            if (!byOffice && (look[Style("print-content")] == "false" || (string?)shapes.FormOf(frame)?.Attribute(OdfNs.Form + "printable") == "false"))
                result.SetAttributeValue(Docx.Wml.Own + "unprinted", 1);
            drawings++;
            return result;
        }
        var size = tone != null ? SizeOf(tone.Look) : 12;
        var owned = shapes.OwnFrame(frame, place.Master);
        var shade = Shows(frame) is "text-box" or "image" && owned ? Shade(frame, look) : default;

        (XElement, Rise)? Placed(XElement graphic, string usual, OdfPlace shown, double inside = 0, bool turned = true)
        {
            double Beside(string side) => OdfUnits.Points(look[Fo("margin-" + side)]) ?? 0;
            // What the effects of a drawing take beside it in Word, where our own files say it.
            (double Left, double Top, double Right, double Bottom)? Effects() =>
                document.Ours && ((string?)frame.Attribute(W + "effectExtent"))?.Split(' ').Select(p => OdfUnits.Points(p) ?? 0).ToArray() is [var l, var t, var r, var b] ? (l, t, r, b) : null;
            var beyond = turned ? Beyond(shown) : default;
            // The lines of a frame that has not the same all round lie within its box, and so do those that stand for a picture that is not there.
            var pictured = inside == 0 && (string?)graphic.Element(A + "graphicData")?.Attribute("uri") == PictureUri && !byOffice && !owned;
            var enclosed = inside == 0 && (usual == "Frame" || Shows(frame) == "image") && !byOffice && !pictured;
            if (!inline && !enclosed && graphic.Element(A + "graphicData")?.Elements().FirstOrDefault()?.Elements().FirstOrDefault(e => e.Name.LocalName == "spPr")?.Element(A + "ln") is { } edge && edge.Element(A + "noFill") == null && (double?)edge.Attribute("w") is > 0 and var thick)
            {
                // The text keeps from the line round a shape; Word counts all of it at the right and below, and LibreOffice all of it at every side of a picture that is drawn (measured).
                var (before, after) = byOffice ? (0, thick / 12700) : pictured ? (thick / 12700, thick / 12700) : (thick / 25400, thick / 25400);
                beyond = (beyond.Left + before, beyond.Top + before, beyond.Right + after, beyond.Bottom + after);
            }
            if (!inline && !byOffice && !document.Ours && !(owned && Shows(frame) is "text-box" or "image") && OdfPaint.Reach(n => look[n]) is var (west, north, east, south))
                beyond = (beyond.Left + west, beyond.Top + north, beyond.Right + east, beyond.Bottom + south);
            if (place.Framed > 0 && !(inline && (string?)graphic.Element(A + "graphicData")?.Attribute("uri") == PictureUri))
            {
                if (place.Lifts == null)
                    return null;
                var lift = new XElement("lift");
                var beside = inline && (stood || byOffice || document.Ours) ? null : StandingOf(frame, look, shown, place, anchor!, inset);
                lift.AddAnnotation(new Floater(Neighbour(graphic, Named(usual), shown.Width, shown.Height), shown.Width, shown.Height, Beside("bottom"), beside));
                return (lift, default);
            }
            if (inline)
            {
                // What it keeps free around it belongs to its line there; that of a turned one lies round it as it is turned, which may be within its box.
                // The text's own frames keep the box they say there in LibreOffice, their pictures turned about its middle (measured).
                if (turned && shown.Turn != 0 && !byOffice && !document.Ours && shapes.OwnFrame(frame, place.Master))
                    beyond = default;
                else if (turned && shown.Turn != 0)
                {
                    var (left, top, right, bottom) = shown.Bounds;
                    var (over, beneath) = document.Ours && !unturned && ((shown.Turn % 180) + 180) % 180 is >= 45 and < 135 ? ((shown.Width - shown.Height) / 2, (shown.Height - shown.Width) / 2) : (0, 0);
                    beyond = (over + shown.X - left, beneath + shown.Y - top, over + right - shown.X - shown.Width, beneath + bottom - shown.Y - shown.Height);
                }
                var around = Effects() ?? (Beside("left") + inside + beyond.Left + shade.Left, Beside("top") + inside + beyond.Top + shade.Top, Beside("right") + inside + beyond.Right + shade.Right,
                    Beside("bottom") + inside + beyond.Bottom + shade.Bottom);
                return (InLine(Named(usual), shown.Width, shown.Height, around, graphic), framed ? default : Raise(frame, look, shown.Height + 2 * inside + shade.Top + shade.Bottom, size, place.Master));
            }
            var box = shown with { X = shown.X - inside - shade.Left, Y = shown.Y - inside - shade.Top, Width = shown.Width + 2 * inside + shade.Left + shade.Right, Height = shown.Height + 2 * inside + shade.Top + shade.Bottom };
            var stands = StandingOf(frame, look, box, place, anchor!, inset);
            stands = stands with { Across = stands.Across + inside + shade.Left, Down = stands.Down + inside + shade.Top };
            if (document.Ours && Spared(frame) is var (left1, top1, right1, bottom1))
                stands = stands with { Room = (stands.Room.Left + left1, stands.Room.Top + top1, stands.Room.Right + right1, stands.Room.Bottom + bottom1) };
            else if (shade != default)
                beyond = (beyond.Left + shade.Left, beyond.Top + shade.Top, beyond.Right + shade.Right, beyond.Bottom + shade.Bottom);
            if (Effects() is var (l, t, r, b) && stands.Room is var free)
                (stands, beyond) = (stands with { Room = (free.Left + beyond.Left - l, free.Top + beyond.Top - t, free.Right + beyond.Right - r, free.Bottom + beyond.Bottom - b) }, (l, t, r, b));
            // Before Word 2013 a drawing that is aligned across stands lower than it is said to by its effects above (see Paginator); our own files say where it is seen.
            if (older && stands is { AlignedAcross: not null, AlignedDown: null })
                stands = stands with { Down = stands.Down - Math.Max(0, beyond.Top) };
            return (Anchored(Named(usual), shown.Width, shown.Height, beyond, graphic, stands), default);
        }

        var content = frame.Name.LocalName == "frame" ? frame.Elements().FirstOrDefault(e => (e.Name.Namespace == OdfNs.Draw || e.Name.Namespace == OdfNs.Table) && e.Name.LocalName is "text-box" or "image" or "object" or "object-ole" or "table" or "plugin" or "floating-frame" or "applet") : null;
        // A frame that says nothing of what it shows is none to LibreOffice: it keeps no room (measured).
        if (frame.Name.LocalName == "frame" && !byOffice && !document.Ours && content?.Name.LocalName is null or "image" or "plugin" or "applet" && !frame.Elements().Any(Says))
            return null;
        switch (content?.Name.LocalName)
        {
            case "text-box" when shapes.LoneFrame(frame, place.Master):
                break;
            case "text-box":
                // In a frame the words of a box in the line stand there themselves, as they do where nobody knows its place: in a cell.
                if (place.Framed > 0 && (place.Lifts == null || place.Celled || stood && new[] { "left", "top", "right", "bottom" }.All(s => EdgeOf(look, s) == null) && Ground(look) == null))
                    return null;
                return TextFrame(frame, content, look, place) is var (text, width, height, half) ? Placed(text, "Frame", at with { X = at.X + half + shade.Left, Y = at.Y + half + shade.Top, Width = width, Height = height, Turn = 0 }, half) : null;
            case "object" when document.Object(content) is { Kind: OdfKind.Formula } formula:
                if (inline && tone != null && Formula(formula, frame, tone) is { } math)
                    return (math, default);
                break;
            case "object" when document.Object(content) is { Kind: OdfKind.Chart } chart:
                var own = chart.Body.Element(OdfNs.Chart + "chart");
                var (wide, high) = (OdfUnits.Points((string?)own?.Attribute(OdfNs.Svg + "width")) ?? 0, OdfUnits.Points((string?)own?.Attribute(OdfNs.Svg + "height")) ?? 0);
                var scale = !byOffice && wide > 0 && high > 0 && at is { Width: > 0, Height: > 0 } ? Math.Sqrt(at.Width / wide * at.Height / high) : 1;
                if (OdfChart.Add(parts, "/word", place.Part, chart, scale) is { } id)
                    return Placed(Graphic("http://schemas.openxmlformats.org/drawingml/2006/chart", new XElement(Ns.C + "chart", new XAttribute(XNamespace.Xmlns + "c", Ns.C.NamespaceName), new XAttribute(R + "id", id))), "Chart", at);
                break;
            case "object" or "object-ole" when shapes.Shapes(frame, place.Part, place.Master, click).FirstOrDefault(s => s.Name == P + "pic") is { } picture && shapes.Embedded(content, place.Part) is var (program, object1):
                return (Embedded(picture, program, object1, at, inline ? null : StandingOf(frame, look, at, place, anchor, inset)), inline && !framed ? Raise(frame, look, at.Height, size, place.Master) : default);
        }
        if (frame.Name == OdfNs.Dr3d + "scene" && shapes.Model(frame, at, place.Part, place.Master) is var (view, model, shown1))
        {
            // The model for programs that know it, and its picture for all others.
            var both = ModelMarkup.Graphics(view, model, shown1);
            return Placed(both.Model, "Scene", at) is var (first, up) && Placed(both.Picture, "Scene", at) is var (second, _)
                ? (new XElement(Mc + "AlternateContent", new XElement(Mc + "Choice", new XAttribute(XNamespace.Xmlns + "am3d", Pptx.Model3D.Am3d.NamespaceName), new XAttribute("Requires", "am3d"), first), new XElement(Mc + "Fallback", second)), up) : null;
        }

        // Where it stands otherwise than its own words say (a size as a share of what stands around it, a turn about its middle), the reader of shapes is told so.
        var told = frame;
        if (at != OdfPlace.Of(frame))
        {
            told = new XElement(frame);
            told.SetAttributeValue(OdfNs.Svg + "width", OdfUnits.PointText(at.Width));
            told.SetAttributeValue(OdfNs.Svg + "height", OdfUnits.PointText(at.Height));
            if (owned && frame.Attribute(OdfNs.Draw + "transform") != null)
                told.SetAttributeValue(OdfNs.Draw + "transform", at.Turning);
        }
        foreach (var shape in shapes.Shapes(told, place.Part, place.Master, null))
        {
            if (Shaped(shape, false, place) is not { } graphic)
                continue;
            var transform = shape.Descendants(A + "xfrm").FirstOrDefault() ?? shape.Descendants(P + "xfrm").FirstOrDefault();
            if (transform == null)
                continue;
            double Number(string element, string name1) => ((double?)transform.Element(A + element)?.Attribute(name1) ?? 0) / 12700;
            var where = new OdfPlace(Number("off", "x"), Number("off", "y"), Number("ext", "cx"), Number("ext", "cy"), ((double?)transform.Attribute("rot") ?? 0) / 60000);
            foreach (var off in graphic.Descendants(A + "xfrm").Take(1).Elements(A + "off"))
            {
                off.SetAttributeValue("x", 0);
                off.SetAttributeValue("y", 0);
            }
            var inside = 0.0;
            if (shape.Name == P + "pic" && frame.Name.LocalName == "frame")
                (inside, where) = Bordered(graphic, look, where, shade);
            var usual = (string?)shape.Descendants(P + "cNvPr").FirstOrDefault()?.Attribute("name") ?? "Shape";
            var uri = graphic.Name.Namespace == Pic ? PictureUri : graphic.Name.Namespace == Wpg ? GroupUri : graphic.Name.Namespace == Wps ? ShapeUri : null;
            var placed = Placed(uri != null ? Graphic(uri, graphic) : graphic, usual, where, inside);
            // One of the text's own pictures is written again as such, with its line and its shadow within its size.
            if (owned && !document.Ours && uri == PictureUri && placed is var (drawing, _))
                drawing.DescendantsAndSelf().FirstOrDefault(e => e.Name.Namespace == Wp && e.Name.LocalName is "inline" or "anchor")?.SetAttributeValue(Docx.Wml.Own + "owned", 1);
            return placed;
        }
        return null;
    }

    /// <summary>Whether something in a frame says where what it shows is found, or holds it itself.</summary>
    static bool Says(XElement held) => held.Name.Namespace == OdfNs.Draw && ((string?)held.Attribute(OdfNs.XLink + "href") is { Length: > 0 } || held.Elements().Any(e => e.Name.LocalName is "binary-data" or "document" or "math"));

    /// <summary>Whether a frame shows a chart.</summary>
    bool Charted(XElement frame) => frame.Element(OdfNs.Draw + "object") is { } held && document.Object(held) is { Kind: OdfKind.Chart };

    /// <summary>What a frame holds: "image", "text-box", "object" …; null for a shape.</summary>
    static string? Shows(XElement frame) =>
        frame.Name.LocalName == "frame" ? frame.Elements().FirstOrDefault(e => (e.Name.Namespace == OdfNs.Draw || e.Name.Namespace == OdfNs.Table) && e.Name.LocalName is "text-box" or "image" or "object" or "object-ole" or "table" or "plugin" or "applet" or "floating-frame")?.Name.LocalName : null;

    /// <summary>The line round a picture: it lies within the frame there, with the padding between it and the picture.</summary>
    (double Inside, OdfPlace Shown) Bordered(XElement picture, OdfLook look, OdfPlace at, (double Left, double Top, double Right, double Bottom) shade)
    {
        var line = EdgeOf(look, "left") ?? EdgeOf(look, "top");
        double[] pads = [Padding(look, "left"), Padding(look, "top"), Padding(look, "right"), Padding(look, "bottom")];
        var properties = picture.Element(Pic + "spPr")!;
        if (Shadow(look) is { } shadow && properties.Element(A + "effectLst") == null)
            (properties.Elements().LastOrDefault(e => e.Name.LocalName is not ("scene3d" or "sp3d" or "extLst")) ?? properties.Elements().Last()).AddAfterSelf(shadow);
        at = at with { X = at.X + shade.Left, Y = at.Y + shade.Top, Width = Math.Max(1, at.Width - shade.Left - shade.Right), Height = Math.Max(1, at.Height - shade.Top - shade.Bottom) };
        if (line == null && shade == default && pads.All(p => p < 0.05))
            return (0, at);
        // Office's own lines run along the edge of the picture.
        var half = byOffice ? 0 : (line?.Width ?? 0) / 2;
        var (width, height) = (Math.Max(1, at.Width - 2 * half), Math.Max(1, at.Height - 2 * half));
        foreach (var extent in properties.Elements(A + "xfrm").Elements(A + "ext"))
        {
            extent.SetAttributeValue("cx", OdfUnits.Emu(width));
            extent.SetAttributeValue("cy", OdfUnits.Emu(height));
        }
        if (line is { } edge)
        {
            properties.Elements(A + "ln").Remove();
            (properties.Elements().LastOrDefault(e => e.Name.LocalName is "prstGeom" or "custGeom" or "solidFill" or "noFill" or "gradFill" or "blipFill" or "pattFill") ?? properties.Elements().Last()).AddAfterSelf(edge.Line());
        }
        if (pads.Any(p => p > 0.05) && picture.Element(Pic + "blipFill")?.Element(A + "stretch") is { } stretch)
        {
            string Share(double pad, double whole) => ((long)Math.Round((pad + half) / whole * 100000)).ToString(CultureInfo.InvariantCulture);
            stretch.ReplaceNodes(new XElement(A + "fillRect", new XAttribute("l", Share(pads[0], width)), new XAttribute("t", Share(pads[1], height)), new XAttribute("r", Share(pads[2], width)), new XAttribute("b", Share(pads[3], height))));
        }
        return (half, at with { X = at.X + half, Y = at.Y + half, Width = width, Height = height });
    }

    /// <summary>
    /// Where a frame stands. Of what moves and turns one of the text's own LibreOffice takes the turn alone, about the middle of the box that
    /// svg:x, svg:y and its size say, also where the size is a share (measured with pictures at a paragraph, in eight turns and four sizes).
    /// </summary>
    OdfPlace PlaceOf(XElement frame, bool master)
    {
        var at = OdfPlace.Of(frame);
        if (byOffice || document.Ours || frame.Attribute(OdfNs.Draw + "transform") == null || !shapes.OwnFrame(frame, master))
            return at;
        double Length(string name) => OdfUnits.Points((string?)frame.Attribute(OdfNs.Svg + name)) ?? 0;
        return new OdfPlace(Length("x"), Length("y"), Length("width"), Length("height"), at.Turn);
    }

    /// <summary>A formula in the line, its letters as large as the frame shows them.</summary>
    XElement? Formula(OdfDocument formula, XElement frame, Tone tone)
    {
        double Set(string name) => OdfUnits.Number(formula.Setting(name)) ?? 0;
        var place = OdfPlace.Of(frame);
        var size = SizeOf(tone.Look);
        if (!byOffice && Set("BaseFontHeight") is > 0 and var points)
        {
            var (width, height) = (Set("ViewAreaWidth") * 72 / 2540, Set("ViewAreaHeight") * 72 / 2540);
            size = points * (width > 0 && height > 0 && place is { Width: > 0, Height: > 0 } ? Math.Min(place.Width / width, place.Height / height) : 1);
        }
        XElement Run(string? color)
        {
            var result = new XElement(W + "rPr", new XElement(W + "rFonts", new XAttribute(W + "ascii", "Cambria Math"), new XAttribute(W + "hAnsi", "Cambria Math")));
            if ((color ?? OdfUnits.Color(tone.Look[Fo("color")])) is { } said)
                result.Add(Said("color", said));
            result.Add(Said("sz", Whole(size * 2)), Said("szCs", Whole(size * 2)));
            return result;
        }
        return OdfPresentation.Bare(formula.Body, Run);
    }

    /// <summary>Another program's document in the text: the picture that shows it, and the document beside it.</summary>
    XElement Embedded(XElement picture, string program, string id, OdfPlace at, Standing? stands)
    {
        var number = (++drawings).ToString(CultureInfo.InvariantCulture);
        var name = "_x0000_s2" + number.PadLeft(3, '0');
        static string Points(double value) => Math.Round(value, 2).ToString(CultureInfo.InvariantCulture) + "pt";
        var style = $"width:{Points(at.Width)};height:{Points(at.Height)}";
        XElement? wrap = null;
        if (stands != null)
        {
            string From(string from) => from switch { "column" => "text", "paragraph" => "text", "character" => "char", _ => from };
            style = $"position:absolute;margin-left:{Points(stands.Across)};margin-top:{Points(stands.Down)};{style};z-index:{(stands.Behind ? -1 : 1) * Math.Max(1, stands.Order - 251658240)};mso-position-horizontal-relative:{From(stands.FromAcross)};mso-position-vertical-relative:{From(stands.FromDown)}"
                + $";mso-wrap-distance-left:{Points(stands.Room.Left)};mso-wrap-distance-top:{Points(stands.Room.Top)};mso-wrap-distance-right:{Points(stands.Room.Right)};mso-wrap-distance-bottom:{Points(stands.Room.Bottom)}";
            wrap = stands.Wrap?.Name.LocalName switch
            {
                "wrapTopAndBottom" => new XElement(Vml.W10 + "wrap", new XAttribute("type", "topAndBottom")),
                "wrapSquare" or "wrapTight" => new XElement(Vml.W10 + "wrap", new XAttribute("type", "square"), (string?)stands.Wrap.Attribute("wrapText") is ("left" or "right" or "largest") and var side ? new XAttribute("side", side) : null),
                _ => null,
            };
        }
        return new XElement(W + "object", new XAttribute(W + "dxaOrig", Twips(at.Width)), new XAttribute(W + "dyaOrig", Twips(at.Height)),
            new XElement(Vml.V + "shape", new XAttribute("id", name), new XAttribute("style", style), new XAttribute("coordsize", "21600,21600"), new XAttribute("path", "m,l,21600r21600,l21600,xe"), new XAttribute("filled", "f"), new XAttribute("stroked", "f"), new XAttribute(Vml.O + "ole", ""),
                stands?.Above is { } above ? new XAttribute(Docx.Wml.Own + "above", Twips(above)) : null,
                new XElement(Vml.V + "imagedata", picture.Descendants(A + "blip").FirstOrDefault()?.Attribute(R + "embed") is { } shown ? new XAttribute(R + "id", shown.Value) : null, new XAttribute(Vml.O + "title", "")), wrap),
            new XElement(Vml.O + "OLEObject", new XAttribute("Type", "Embed"), new XAttribute("ProgID", program), new XAttribute("ShapeID", name), new XAttribute("DrawAspect", "Content"), new XAttribute("ObjectID", "_1" + number.PadLeft(9, '0')), new XAttribute(R + "id", id)));
    }

    sealed partial class Story
    {
        sealed partial class Line
        {
            /// <summary>What the paragraph takes at the left and right and above itself.</summary>
            public (double Left, double Right, double Before, bool Backwards) Inset { get; set; }

            /// <summary>How its paragraph is aligned.</summary>
            public string? Aligned { get; set; }

            /// <summary>The paragraphs before this one that hold the pictures which stand over its text in a frame.</summary>
            public List<XElement> Heads { get; } = [];

            /// <summary>How much room the shapes that stand over its text in a frame take from it.</summary>
            public double Above { get; private set; }

            /// <summary>Gives a shape in the text of a frame its place beside the frame's own box.</summary>
            void Raised(Floater lift)
            {
                var begin = words.Estimated(story.Result, place.Width);
                var x = lift.Stands?.Across ?? Inset.Left + (place.Width - Inset.Left - Inset.Right - lift.Width) * Aligned switch { "center" => 0.5, "end" or "right" => 1, _ => 0 };
                var y = lift.Stands?.Down ?? Inset.Before + Above;
                Move(lift.Shape, x, begin + y);
                place.Lifts!.Add(new Lifted(lift.Shape, lift.Stands is { Behind: true }));
                if (lift.Stands == null || lift.Stands.Wrap?.Name.LocalName == "wrapTopAndBottom")
                    Above = Math.Max(Above, y + lift.Height + lift.Below - Inset.Before);
            }

            /// <summary>The paragraph of a picture that stands over the text of a frame.</summary>
            XElement Head(XElement content, OdfLook look, XElement frame)
            {
                var (where, from) = (look[Style("horizontal-pos")] ?? "from-left", look[Style("horizontal-rel")] ?? "paragraph");
                var own = from is "paragraph-content" or "frame-content";
                double Said(string name) => OdfUnits.Points((string?)frame.Attribute(OdfNs.Svg + name)) ?? 0;
                // Where it says how far below it stands, its own distance above lies within that; one that stands higher than its
                // paragraph's text reaches into the distance above that.
                var before = Heads.Count > 0 ? 0 : Math.Max(0, (look[Style("vertical-rel")] == "paragraph-content" ? Inset.Before : 0)
                    + (look[Style("vertical-pos")] is null or "from-top" ? Said("y") - (words.byOffice || words.document.Ours ? 0 : OdfUnits.Points(look[Fo("margin-top")]) ?? 0) : 0));
                var left = (own ? Inset.Left : 0) + (where is "center" or "right" or "outside" or "left" or "inside" ? 0 : Said("x"));
                var properties = new XElement(W + "pPr", new XElement(W + "keepNext"), new XElement(W + "spacing", new XAttribute(W + "before", Twips(before)), new XAttribute(W + "after", 0), new XAttribute(W + "line", 240), new XAttribute(W + "lineRule", "auto")),
                    new XElement(W + "ind", new XAttribute(W + "left", Twips(left)), new XAttribute(W + "right", Twips(own ? Inset.Right : 0)), new XAttribute(W + "firstLine", 0)),
                    OdfWords.Said("jc", where switch { "center" => "center", "right" or "outside" => "right", _ => "left" }), new XElement(W + "rPr", OdfWords.Said("sz", "2"), OdfWords.Said("szCs", "2")));
                return new XElement(W + "p", properties, new XElement(W + "r", content));
            }

            /// <summary>Puts a frame, picture, shape or object in the line, or beside the text at this place.</summary>
            public void Stand(XElement frame, Tone tone)
            {
                if (Floating(frame, place) != null || words.Framing(frame, place) != null)
                    return;
                if (words.Drawn(frame, place, tone, null, Inset) is not var (content, raise))
                {
                    // A box within a box: its words stand here themselves.
                    if (place.Framed > 0 && frame.DescendantsAndSelf(OdfNs.Draw + "text-box").FirstOrDefault() is { } box)
                    {
                        var several = false;
                        foreach (var p in box.Descendants().Where(e => (e.Name == Text("p") || e.Name == Text("h")) && e.Ancestors(OdfNs.Draw + "text-box").First() == box))
                        {
                            if (several)
                                Put(new XElement(W + "br"), tone);
                            several = true;
                            var style = words.styles.Find("paragraph", (string?)p.Attribute(Text("style-name")), place.Master);
                            Inline(p, new Tone(words.LooksOf(style).Text, null, "c:" + (style?.Name ?? "")));
                        }
                    }
                    return;
                }
                if (content.Annotation<Floater>() is { } lift)
                {
                    Raised(lift);
                    return;
                }
                if (place.Framed > 0 && Shows(frame) is "image" or "object" or "object-ole" && words.shapes.Look(frame, place.Master) is var look && look[Style("wrap")] == "none" && ((string?)frame.Attribute(Text("anchor-type")) ?? look[Text("anchor-type")]) is not (null or "as-char"))
                {
                    Heads.Add(Head(content, look, frame));
                    return;
                }
                if (content.Name.Namespace == OdfMath.M)
                {
                    holder.Add(content);
                    space = false;
                    return;
                }
                if (!words.byOffice && !words.document.Ours && (Math.Abs(raise.Points) > 0.01 || raise.Sinks > 0 || raise.At != null))
                {
                    // Not those that stand in the frame's own text, which have a place of their own.
                    static IEnumerable<XElement> Outer(XElement e) => e.Name == W + "drawing" || e.Name == W + "object" ? [e] : e.Elements().SelectMany(Outer);
                    foreach (var drawing in Outer(content))
                        drawing.Add(raise.At is { } at ? new XAttribute(Wml.Own + "at", at) : new XAttribute(Wml.Own + "raise", Math.Round(raise.Points + raise.Sinks * raise.Height, 3)),
                            raise is { At: null, Sinks: > 0 } ? new XAttribute(Wml.Own + "sinks", raise.Sinks) : null);
                }
                if (Math.Abs(raise.Points) > 0.4)
                {
                    var raised = tone with { Look = tone.Look, Key = tone.Key };
                    var run = Run(raised, "", false);
                    var properties = run.Element(W + "rPr");
                    if (properties == null)
                        run.AddFirst(properties = new XElement(W + "rPr"));
                    properties.Elements(W + "position").Remove();
                    properties.Add(Said("position", Whole(raise.Points * 2)));
                    Order(properties, LetterOrder);
                    run.Add(content);
                    Add(run);
                }
                else
                    Put(content, tone);
                space = false;
            }
        }
    }
}
