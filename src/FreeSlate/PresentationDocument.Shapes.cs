using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Odf;
using FreeSlate.Opc;
using FreeSlate.Pptx;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate;

/// <summary>The kinds of connectors.</summary>
public enum ConnectorKind
{
    /// <summary>A straight line.</summary>
    Straight,
    /// <summary>One that turns at right angles.</summary>
    Elbow,
    Curved,
}

/// <summary>Where shapes are lined up (<see cref="PresentationDocument.Align"/>).</summary>
public enum ShapeAlignment
{
    Left,
    Center,
    Right,
    Top,
    Middle,
    Bottom,
}

// Shapes, lines, connectors and outlines put on slides, shapes grouped, lined up and copied (catalog: drawing.shapes, drawing.connectors, drawing.custom-geometry, drawing.groups). New ones look as PowerPoint's
// object model makes them: 181 kinds of shapes, lines, connectors and freeforms, measured with PowerPoint 365.
public sealed partial class PresentationDocument
{
    /// <summary>What stands on a slide, from the lowest to the uppermost; the objects of a group are its <see cref="SlideShape.Members"/>.</summary>
    /// <param name="slide">The slide's id, or the slide itself.</param>
    /// <exception cref="ArgumentException">There is no such slide.</exception>
    public IReadOnlyList<SlideShape> Objects(uint slide) =>
        TreeOf(RootOf(PartOf(slide))) is { } tree ? [.. MarkupCompatibility.Shown(tree).Where(IsShape).Select(e => new SlideShape(this, slide, ShapeId(e)))] : [];

    /// <summary>A shape of a slide, also one in a group, by the id it has there (see <see cref="Shapes(uint)"/>).</summary>
    /// <exception cref="ArgumentException">The slide has no such shape, or there is no such slide.</exception>
    public SlideShape Shape(uint slide, uint shape)
    {
        _ = AnyOf(slide);
        return Find(slide, shape) != null ? new SlideShape(this, slide, shape) : throw new ArgumentException($"The slide has no shape {shape}.", nameof(shape));
    }

    /// <summary>The first shape of a slide with a name, as the selection pane shows it, also one in a group; null for none.</summary>
    public SlideShape? Shape(uint slide, string name) =>
        Everything(Tree(AnyOf(slide))).FirstOrDefault(e => Shape(e).Str("name") == name) is { } found ? new SlideShape(this, slide, ShapeId(found)) : null;

    /// <summary>The first placeholder of a kind on a slide; null for none. The title of a title slide counts as a title, a text as a content, and the other way round.</summary>
    public SlideShape? Placeholder(uint slide, PlaceholderKind kind)
    {
        var all = Everything(Tree(AnyOf(slide))).Select(e => (Shape: e, Placeholders.Ph(e))).Where(e => e.Item2 != null).Select(e => (e.Shape, Kind: PlaceholderOf(e.Item2!))).ToList();
        static PlaceholderKind Alike(PlaceholderKind kind) => kind switch { PlaceholderKind.Title => PlaceholderKind.CenteredTitle, PlaceholderKind.CenteredTitle => PlaceholderKind.Title, PlaceholderKind.Body => PlaceholderKind.Content, PlaceholderKind.Content => PlaceholderKind.Body, _ => kind };
        var found = all.Find(e => e.Kind == kind).Shape ?? all.Find(e => e.Kind == Alike(kind)).Shape;
        return found == null ? null : new SlideShape(this, slide, ShapeId(found));
    }

    /// <summary>The next free id of a slide's shapes.</summary>
    static uint NextId(XElement root)
    {
        var greatest = root.Descendants().Where(e => e.Name.LocalName == "cNvPr").Select(e => e.Long("id") ?? 0).DefaultIfEmpty(0).Max();
        return greatest is >= 0 and < uint.MaxValue ? (uint)(greatest + 1) : throw new NotSupportedException("The slide's shapes have used up the ids.");
    }

    /// <summary>Puts an element over all others of a slide.</summary>
    static void Lay(XElement root, XElement shape)
    {
        var tree = TreeOf(root) ?? throw new NotSupportedException("The slide has no shape tree.");
        // What is drawn on a layout or a master is marked as the user's own (measured).
        foreach (var said in root.Name.LocalName == "sld" ? [] : shape.DescendantsAndSelf(Ns.P + "nvPr").Where(e => e.Element(Ns.P + "ph") == null).ToList())
            said.SetAttributeValue("userDrawn", "1");
        if (tree.Element(Ns.P + "extLst") is { } extension)
            extension.AddBeforeSelf(shape);
        else
            tree.Add(shape);
    }

    /// <summary>Puts a new object on a slide.</summary>
    /// <param name="name">What it is called, without its number.</param>
    internal SlideShape Added(uint slide, string name, Func<Edit, uint, string, XElement> make) => Edited(edit =>
    {
        var root = edit.Root(PartOf(slide));
        var id = NextId(root);
        var made = make(edit, id, $"{name} {(id - 1).ToString(CultureInfo.InvariantCulture)}");
        Lay(root, made);
        return new SlideShape(this, slide, id);
    });

    /// <summary>What the theme of a slide says new shapes ("spDef"), lines ("lnDef") or text boxes ("txDef") look like; null where it says nothing.</summary>
    Func<string, XElement?> Defaults(uint slide)
    {
        var master = At(slide).MasterPart;
        var theme = master == null ? null : package.FirstRelationship(master, "theme")?.Target;
        var said = theme != null && package.Exists(theme) ? context.Load(theme).Root?.Element(Ns.A + "objectDefaults") : null;
        return name => said?.Element(Ns.A + name);
    }

    /// <summary>A slide, a layout or a master with its layout, master and theme as they read now.</summary>
    internal SlideContext At(uint slide) => Seen(AnyOf(slide));

    /// <summary>A shape as the sheets' markup makes it, on a slide: PowerPoint's shapes are the same but for the names, and that their text stands in the middle.</summary>
    static XElement OnSlide(XElement made)
    {
        XNamespace xdr = DrawingMarkup.DrawingNamespace;
        XElement Named(XElement element) => new(element.Name.Namespace == xdr ? Ns.P + element.Name.LocalName : element.Name, element.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name.LocalName is not ("macro" or "textlink")),
            element.Nodes().Select(n => n is XElement inner ? Named(inner) : n));
        var shape = Named(made);
        shape.Elements().First().Add(new XElement(Ns.P + "nvPr"));
        if (shape.Element(Ns.P + "txBody") is { } body)
        {
            var letters = body.Descendants(Ns.A + "endParaRPr").FirstOrDefault()?.Elements().Select(e => new XElement(e)).ToList();
            body.ReplaceNodes(new XElement(Ns.A + "bodyPr", new XAttribute("rtlCol", "0"), new XAttribute("anchor", "ctr")), new XElement(Ns.A + "lstStyle"),
                new XElement(Ns.A + "p", new XElement(Ns.A + "pPr", new XAttribute("algn", "ctr")), new XElement(Ns.A + "endParaRPr", new XAttribute("lang", "en-US"), letters)));
        }
        return shape;
    }

    static (long X, long Y, long Width, long Height) Box(double left, double top, double width, double height)
    {
        if (!(width >= 0 && height >= 0 && width <= 169000 && height <= 169000 && double.Abs(left) <= 169000 && double.Abs(top) <= 169000))
            throw new ArgumentOutOfRangeException(nameof(width), "A shape is placed at a point and is at least empty, and at most 169000 points from the slide.");
        return (Emu(left), Emu(top), Emu(width), Emu(height));
    }

    /// <summary>Puts a shape on a slide, over all others, at a place and in a size given in points, filled in the theme's first accent as PowerPoint's new shapes are.</summary>
    /// <param name="slide">The slide's id.</param>
    /// <param name="preset">The shape by the name files give it (ECMA-376 Part 1, 20.1.10.56): rect, roundRect, ellipse, rightArrow, star5 and so on.</param>
    /// <param name="text">Its text, a paragraph for each line ("\n"), a line break as "\v".</param>
    public SlideShape AddShape(uint slide, string preset, double left, double top, double width, double height, string? text = null)
    {
        ArgumentNullException.ThrowIfNull(preset);
        if (PresetGeometries.Get(preset) == null)
            throw new ArgumentException($"There is no shape '{preset}'.", nameof(preset));
        if (preset == "line" || preset.Contains("Connector", StringComparison.Ordinal))
            throw new ArgumentException("Lines and connectors are drawn from one place to another: AddLine, AddConnector.", nameof(preset));
        var box = Box(left, top, width, height);
        var defaults = Defaults(slide);
        return Added(slide, ShapeKinds.Of(preset)?.English ?? "Shape", (edit, id, name) =>
        {
            var made = Xlsx.SheetDrawing.Dressed(OnSlide(DrawingMarkup.Shape((int)id, name, preset, box, false)), defaults, DrawingMarkup.IsLine(preset));
            return Worded(edit, slide, made, text);
        });
    }

    XElement Worded(Edit edit, uint slide, XElement shape, string? text)
    {
        if (string.IsNullOrEmpty(text))
            return shape;
        SlideWords.Write(shape, text);
        edit.Fits.Add((PartOf(slide), ShapeId(shape)));
        return shape;
    }

    /// <summary>Draws a straight line from one place to another, in points, over all other shapes.</summary>
    public SlideShape AddLine(uint slide, double fromLeft, double fromTop, double toLeft, double toTop) => Line(slide, "line", "Straight Connector", (fromLeft, fromTop), (toLeft, toTop));

    static readonly (string Preset, string Name)[] ConnectorKinds = [("straightConnector1", "Straight Arrow Connector"), ("bentConnector3", "Connector: Elbow"), ("curvedConnector3", "Connector: Curved")];

    /// <summary>Draws a connector from one place to another, in points; <see cref="SlideShape.Connect"/> hangs its ends on shapes, <see cref="Connect"/> makes one between two.</summary>
    public SlideShape AddConnector(uint slide, ConnectorKind kind, double fromLeft, double fromTop, double toLeft, double toTop) =>
        Line(slide, ConnectorKinds[(int)kind].Preset, ConnectorKinds[(int)kind].Name, (fromLeft, fromTop), (toLeft, toTop));

    /// <summary>
    /// Connects two shapes of a slide by a line that follows them when they move. Its ends hang on places of the shapes, counted from 0 as files count them (of a rectangle: above, left, below, right); left out,
    /// on the two that lie nearest to each other.
    /// </summary>
    public SlideShape Connect(uint slide, ConnectorKind kind, uint from, uint to, int? fromSite = null, int? toSite = null) => Edited(_ =>
    {
        var made = AddConnector(slide, kind, 0, 0, 1, 1);
        if (fromSite == null && toSite == null)
        {
            made.Connect(from, 0, begins: true);
            made.Connect(to, 0, begins: false);
            made.Reroute();
            return made;
        }
        var (starts, ends) = (Shape(slide, from).Sites, Shape(slide, to).Sites);
        if (starts.Count == 0 || ends.Count == 0)
            throw new InvalidOperationException("One of the shapes has no places a connector hangs on.");
        // The place left out is the one nearest to the other.
        static int Nearest(IReadOnlyList<(double Left, double Top)> all, (double Left, double Top) to) => Enumerable.Range(0, all.Count).MinBy(i => Math.Pow(all[i].Left - to.Left, 2) + Math.Pow(all[i].Top - to.Top, 2));
        var (first, second) = (fromSite ?? Nearest(starts, ends.ElementAtOrDefault(toSite!.Value)), toSite ?? Nearest(ends, starts.ElementAtOrDefault(fromSite!.Value)));
        made.Connect(from, first, begins: true);
        made.Connect(to, second, begins: false);
        return made;
    });

    SlideShape Line(uint slide, string preset, string name, (double Left, double Top) from, (double Left, double Top) to)
    {
        var box = Box(Math.Min(from.Left, to.Left), Math.Min(from.Top, to.Top), Math.Abs(to.Left - from.Left), Math.Abs(to.Top - from.Top));
        var defaults = Defaults(slide);
        return Added(slide, name, (_, id, called) =>
        {
            var made = OnSlide(DrawingMarkup.Line((int)id, called, box, to.Left < from.Left, to.Top < from.Top));
            made.Element(Ns.P + "spPr")!.Element(Ns.A + "prstGeom")!.SetAttributeValue("prst", preset);
            return Xlsx.SheetDrawing.Dressed(made, defaults, true);
        });
    }

    /// <summary>
    /// Draws an outline of its own on a slide: lines and curves given as a path as SVG writes one ("M 100 100 L 200 100 C 250 100 250 200 200 200 Z"), in points on the slide. A closed one is filled as shapes
    /// are, an open one is drawn as lines are.
    /// </summary>
    /// <exception cref="ArgumentException">The path draws nothing.</exception>
    public SlideShape AddFreeform(uint slide, string path)
    {
        ArgumentNullException.ThrowIfNull(path);
        var (geometry, box, closed) = Outlined(path);
        var defaults = Defaults(slide);
        return Added(slide, "Freeform: Shape", (_, id, name) =>
        {
            var made = OnSlide(DrawingMarkup.Shape((int)id, name, closed ? "rect" : "arc", box, false));
            made.Element(Ns.P + "spPr")!.Element(Ns.A + "prstGeom")!.ReplaceWith(geometry);
            return Xlsx.SheetDrawing.Dressed(made, defaults, !closed);
        });
    }

    /// <summary>The geometry a path as SVG writes it draws, and the box around what is drawn.</summary>
    internal static (XElement Geometry, (long X, long Y, long Width, long Height) Box, bool Closed) Outlined(string path)
    {
        var read = OdfPath.Svg(path);
        var steps = read.Parts.SelectMany(p => p.Steps).ToList();
        if (steps.Count(s => s.Step != OdfPath.Step.Move) == 0)
            throw new ArgumentException("The path draws nothing.", nameof(path));
        var (left, top, right, bottom) = (double.MaxValue, double.MaxValue, double.MinValue, double.MinValue);
        void Take(double x, double y) => (left, top, right, bottom) = (Math.Min(left, x), Math.Min(top, y), Math.Max(right, x), Math.Max(bottom, y));
        var at = (X: 0.0, Y: 0.0);
        foreach (var (step, p) in steps)
        {
            if (p.Any(v => !(Math.Abs(v) <= 169000)))
                throw new ArgumentException("The path leaves the slide too far.", nameof(path));
            if (step == OdfPath.Step.Curve)
            {
                // A curve bulges less than its points say.
                for (var k = 0; k <= 64; k++)
                {
                    var (t, u) = (k / 64.0, 1 - k / 64.0);
                    Take(u * u * u * at.X + 3 * u * u * t * p[0] + 3 * u * t * t * p[2] + t * t * t * p[4], u * u * u * at.Y + 3 * u * u * t * p[1] + 3 * u * t * t * p[3] + t * t * t * p[5]);
                }
            }
            else if (step != OdfPath.Step.Close)
                Take(p[0], p[1]);
            if (p.Length >= 2)
                at = (p[^2], p[^1]);
        }
        var closed = steps.Any(s => s.Step == OdfPath.Step.Close);
        var geometry = read.Custom(right - left, bottom - top, (x, y) => (x - left, y - top));
        return (geometry, Box(left, top, Math.Max(right - left, 1 / Units.EmuPerPoint), Math.Max(bottom - top, 1 / Units.EmuPerPoint)), closed);
    }

    // ---- Several shapes

    List<XElement> Chosen(uint slide, IEnumerable<uint> shapes, int atLeast)
    {
        var found = shapes.Distinct().Select(id => Find(slide, id) ?? throw new ArgumentException($"The slide has no shape {id}.", nameof(shapes))).ToList();
        return found.Count >= atLeast ? found : throw new ArgumentException($"It takes {atLeast} shapes at least.", nameof(shapes));
    }

    /// <summary>Holds shapes of a slide together as a group, in the place of the uppermost of them.</summary>
    /// <exception cref="InvalidOperationException">One of them is a placeholder or a table, which PowerPoint does not group, or they do not lie in one group.</exception>
    public SlideShape Group(uint slide, params IReadOnlyList<uint> shapes)
    {
        ArgumentNullException.ThrowIfNull(shapes);
        return Edited(edit =>
        {
            var root = edit.Root(PartOf(slide));
            var chosen = Chosen(slide, shapes, 2);
            if (chosen.Any(e => Placeholders.Ph(e) != null || KindOf(e) == SlideShapeKind.Table))
                throw new InvalidOperationException("Placeholders and tables are not grouped.");
            if (chosen.Select(GroupOf).Distinct().Count() > 1)
                throw new InvalidOperationException("The shapes do not lie in one group.");
            var units = chosen.Select(Unit).ToHashSet();
            var ordered = chosen.OrderBy(e => Unit(e).ElementsBeforeSelf().Count()).ToList();
            var frames = ordered.Select(e => e.Name.LocalName == "graphicFrame" ? Read(e.Element(Ns.P + "xfrm")) : ObjectFrame.Of(e)).ToList();
            var id = NextId(root);
            XElement Pair(string name, string x, string y) => new(Ns.A + name, new XAttribute(x, 0), new XAttribute(y, 0));
            var made = new XElement(Ns.P + "grpSp",
                new XElement(Ns.P + "nvGrpSpPr", new XElement(Ns.P + "cNvPr", new XAttribute("id", id), new XAttribute("name", $"Group {id - 1}")), new XElement(Ns.P + "cNvGrpSpPr"), new XElement(Ns.P + "nvPr")),
                new XElement(Ns.P + "grpSpPr", new XElement(Ns.A + "xfrm", Pair("off", "x", "y"), Pair("ext", "cx", "cy"), Pair("chOff", "x", "y"), Pair("chExt", "cx", "cy"))));
            Unit(ordered[^1]).AddAfterSelf(made);
            foreach (var unit in ordered.Select(Unit).ToList())
            {
                unit.Remove();
                made.Add(unit);
            }
            // The box goes about the boxes the members have before they are turned (measured, as in Excel).
            var box = ObjectFrame.Around(frames);
            Write(made, new ObjectFrame(box.X, box.Y, box.Width, box.Height), box);
            return new SlideShape(this, slide, id);
        });
    }

    /// <summary>Lines shapes up by an edge or their middles: with one another, or with the slide.</summary>
    /// <param name="toSlide">Whether they are lined up with the slide; else with what all of them cover together, which takes two at least.</param>
    public void Align(uint slide, IReadOnlyList<uint> shapes, ShapeAlignment alignment, bool toSlide = false) => Edited(_ =>
    {
        var all = Chosen(slide, shapes, toSlide ? 1 : 2).Select(e => (Shape: e, Frame: FrameOf(slide, e))).ToList();
        // What counts are the edges of what a shape covers as it is turned (measured).
        var covers = all.Select(s => s.Frame.Covers).ToList();
        var (left, top, right, bottom) = toSlide ? (0, 0, context.SlideWidth, context.SlideHeight) : (covers.Min(c => c.Left), covers.Min(c => c.Top), covers.Max(c => c.Right), covers.Max(c => c.Bottom));
        for (var i = 0; i < all.Count; i++)
        {
            var (shape, frame) = all[i];
            var cover = covers[i];
            var (across, down) = alignment switch
            {
                ShapeAlignment.Left => (left - cover.Left, 0),
                ShapeAlignment.Center => ((left + right - cover.Left - cover.Right) / 2, 0),
                ShapeAlignment.Right => (right - cover.Right, 0),
                ShapeAlignment.Top => (0, top - cover.Top),
                ShapeAlignment.Middle => (0, (top + bottom - cover.Top - cover.Bottom) / 2),
                ShapeAlignment.Bottom => (0.0, bottom - cover.Bottom),
                _ => throw new ArgumentOutOfRangeException(nameof(alignment)),
            };
            if (across != 0 || down != 0)
                PutFrame(slide, shape, frame with { X = frame.X + across, Y = frame.Y + down });
        }
    });

    /// <summary>Gives shapes the same room between one another, from left to right or with <paramref name="down"/> from top to bottom.</summary>
    /// <param name="toSlide">Whether they are spread over the whole slide, with the same room at its edges; else the two outermost stay, which takes three at least.</param>
    public void Distribute(uint slide, IReadOnlyList<uint> shapes, bool down = false, bool toSlide = false) => Edited(_ =>
    {
        // What counts are the boxes of the shapes, of those that lie across turned by a quarter (measured).
        var all = Chosen(slide, shapes, toSlide ? 1 : 3).Select(e => (Shape: e, Frame: FrameOf(slide, e))).Select(s => (s.Shape, s.Frame, Box: s.Frame.Box))
            .Select(s => (s.Shape, s.Frame, Start: down ? s.Box.Y : s.Box.X, Size: down ? s.Box.Height : s.Box.Width)).OrderBy(s => s.Start).ToList();
        var taken = all.Sum(s => s.Size);
        var (from, to) = toSlide ? (0, down ? context.SlideHeight : context.SlideWidth) : (all.Min(s => s.Start), all.Max(s => s.Start + s.Size));
        var gap = (to - from - taken) / (toSlide ? all.Count + 1 : all.Count - 1);
        var at = from + (toSlide ? gap : 0);
        foreach (var (shape, frame, start, size) in all)
        {
            var step = at - start;
            if (Math.Abs(step) >= 0.5)
                PutFrame(slide, shape, down ? frame with { Y = frame.Y + step } : frame with { X = frame.X + step });
            at += size + gap;
        }
    });
}
