using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing.Geometry;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx;

// What macros ask and change of shapes beside their places: the outline and its numbers, looks, texts, the order they lie in, what connectors hang on.
public sealed partial class SheetDrawing
{
    /// <summary>Where the fill, the line and the effects are said.</summary>
    internal FormatPlace Formats => new ShapePlace(Home.Workbook, Home.DrawingPart, () => Shape, Change);

    /// <summary>Whether the object says a look of its own: a chart does not, whose area has one.</summary>
    internal bool HasFormats => Shape.Elements().Any(e => e.Name.LocalName is "spPr" or "grpSpPr");

    /// <summary>The object's element in the drawing, to be read only.</summary>
    internal XElement Markup => Shape;

    /// <summary>Makes several changes of the object at once.</summary>
    internal void Together(Action change) => Change(change);

    const string Graphics = "graphicData";

    /// <summary>What a frame holds that is no chart, by the address files name it by.</summary>
    string? Framing => Shape.Name.LocalName == "graphicFrame" ? (string?)Shape.Descendants(A + Graphics).FirstOrDefault()?.Attribute("uri") : null;

    internal bool IsSmartArt => Framing?.EndsWith("/diagram", StringComparison.Ordinal) == true;

    internal bool IsSlicer => Framing?.EndsWith("/slicer", StringComparison.Ordinal) == true || Framing?.EndsWith("/timeslicer", StringComparison.Ordinal) == true;

    /// <summary>The number the drawing names the object by.</summary>
    internal int Number => (int)Math.Clamp(Dml.Number(Named, "id", 0), int.MinValue, int.MaxValue);

    /// <summary>The name of the preset shape; null for an outline of its own, and for what has none.</summary>
    internal string? Preset => Shape.Elements().FirstOrDefault(e => e.Name.LocalName == "spPr")?.Element(A + "prstGeom") is { } geometry ? (string?)geometry.Attribute("prst") : null;

    internal bool IsTextBox => Shape.Elements().FirstOrDefault()?.Elements().FirstOrDefault(e => e.Name.LocalName == "cNvSpPr") is { } box && SheetSections.Flag(box, "txBox", false);

    /// <summary>The title a screen reader says before the description.</summary>
    internal string Title
    {
        get => (string?)Named.Attribute("title") ?? "";
        set => Change(() => Named.SetAttributeValue("title", string.IsNullOrEmpty(value) ? null : value));
    }

    const string DecorativeExtension = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}";
    static readonly XNamespace Decoration = "http://schemas.microsoft.com/office/drawing/2017/decorative";

    /// <summary>Whether the object only decorates the sheet, so that screen readers pass over it.</summary>
    internal bool Decorative
    {
        get => (string?)Dml.Extension(Named, DecorativeExtension)?.Attribute("val") is "1" or "true";
        set => Change(() => Dml.Extend(Named, DecorativeExtension, value ? new XElement(Decoration + "decorative", new XAttribute(XNamespace.Xmlns + "adec", Decoration.NamespaceName), new XAttribute("val", "1")) : null,
            ["hlinkClick", "hlinkHover", "extLst"]));
    }

    /// <summary>The element that says what cannot be done with the object, and what it is called for its kind.</summary>
    (XElement? Holder, string Name) Locks
    {
        get
        {
            var holder = Shape.Elements().FirstOrDefault()?.Elements().Skip(1).FirstOrDefault();
            return (holder, holder?.Name.LocalName switch { "cNvPicPr" => "picLocks", "cNvCxnSpPr" => "cxnSpLocks", "cNvGrpSpPr" => "grpSpLocks", "cNvGraphicFramePr" => "graphicFrameLocks", _ => "spLocks" });
        }
    }

    /// <summary>The cells the first and the last corner of the object lie in; one that ends with a cell reaches into the next (measured: over C4:E8 it goes to F9).</summary>
    internal (CellRef First, CellRef Last) Corners
    {
        get
        {
            var geometry = new DrawingEdits.Geometry(Sheet);
            var box = Box(geometry);
            var (left, top) = Corner(geometry);
            var (from, to) = (geometry.Marker(left + box.X, top + box.Y), geometry.Marker(left + box.X + box.Width, top + box.Y + box.Height));
            return (new CellRef(from.Row, from.Column), new CellRef(to.Row, to.Column));
        }
    }

    /// <summary>Mirrors the object across, or down; one that is turned is turned the other way then, as its mirror image is (measured).</summary>
    internal void Mirror(bool down) => Change(() =>
    {
        if (Transform is not { } transform)
            return;
        var name = down ? "flipV" : "flipH";
        transform.SetAttributeValue(name, SheetSections.Flag(transform, name, false) ? null : "1");
        if (Rotation is not 0 and var turned)
        {
            var (x, y, width, height) = Now;
            Move(x, y, width, height, 360 - turned);
        }
    });

    /// <summary>How the object is shown without colors (ECMA-376 Part 1, 20.1.10.10), by its number for macros; 1 where nothing is said.</summary>
    internal int ColorlessWay
    {
        get => Math.Max(1, Array.IndexOf(Colorless, (string?)Looks?.Attribute("bwMode") ?? "auto"));
        set => Change(() => Looks?.SetAttributeValue("bwMode", value == 1 ? null : Colorless[value]));
    }

    internal static readonly string[] Colorless = ["clr", "auto", "gray", "ltGray", "invGray", "grayWhite", "blackGray", "blackWhite", "black", "white", "hidden"];

    XElement? Looks => Shape.Elements().FirstOrDefault(e => e.Name.LocalName is "spPr" or "grpSpPr");

    /// <summary>Whether the outline has two ends that can carry arrowheads: a line, an arc, a bracket, an outline of its own that is not closed.</summary>
    internal bool HasEnds => Kind == DrawingKind.Connector || (Preset is { } preset ? preset is "line" or "lineInv" or "arc" || preset.EndsWith("Bracket", StringComparison.Ordinal) || preset.EndsWith("Brace", StringComparison.Ordinal)
        || preset.EndsWith("Pair", StringComparison.Ordinal) || preset.Contains("allout", StringComparison.Ordinal) && !preset.StartsWith("wedge", StringComparison.Ordinal)
        : Geometry is { } geometry && !geometry.Descendants(A + "close").Any());

    /// <summary>Whether width and height keep their relation when one of them is changed.</summary>
    internal bool KeepsRatio
    {
        get => Locks is ({ } holder, var name) && holder.Element(A + name) is { } locks && SheetSections.Flag(locks, "noChangeAspect", false);
        set => Change(() =>
        {
            if (Locks is not ({ } holder, var name))
                return;
            var locks = holder.Element(A + name);
            if (locks == null)
            {
                if (!value)
                    return;
                holder.AddFirst(locks = new XElement(A + name));
            }
            SheetSections.Flag(locks, "noChangeAspect", value, false);
            if (!locks.HasAttributes && !locks.HasElements)
                locks.Remove();
        });
    }

    // ---- The outline

    /// <summary>Gives a shape another outline, by the name files give it; its numbers are those the new one begins with.</summary>
    /// <summary>Whether a picture says which file outside it was taken from and follows.</summary>
    internal bool IsLinked => ModelElement?.Attribute(XName.Get("link", RangeEditor.RelationshipsNamespace)) != null || Kind == DrawingKind.Picture && Shape.Descendants(A + "blip").FirstOrDefault()?.Attribute(XName.Get("link", RangeEditor.RelationshipsNamespace)) != null;

    /// <summary>Notes with a picture the file it was taken from, beside the bytes that are in the workbook.</summary>
    internal void LinkTo(string path) => Change(() =>
    {
        ModelElement?.SetAttributeValue(XName.Get("link", RangeEditor.RelationshipsNamespace), RangeEditor.AddRelationship(Home.Workbook.Package, part, Models.ModelMarkup.Relationship, "file:///" + path, external: true));
        if (Shape.Descendants(A + "blip").FirstOrDefault() is { } blip)
        {
            blip.SetAttributeValue(XName.Get("link", RangeEditor.RelationshipsNamespace),
                RangeEditor.AddRelationship(Home.Workbook.Package, part, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", "file:///" + path, true));
        }
    });

    internal void Reshape(string preset) => Change(() =>
    {
        if (Geometry is { } geometry)
            geometry.ReplaceWith(new XElement(A + "prstGeom", new XAttribute("prst", preset), new XElement(A + "avLst")));
    });

    internal IReadOnlyList<double> Adjustments => ShapeOutline.Adjustments(Geometry);

    internal void Adjust(int place, double value) => Change(() =>
    {
        if (Geometry is { } geometry)
            ShapeOutline.Adjust(geometry, place, value);
    });

    /// <summary>The points of an outline of its own, on the sheet; empty for a preset shape.</summary>
    internal List<OutlineNode> Nodes(out bool closed)
    {
        closed = false;
        return Geometry is { } geometry ? ShapeOutline.Nodes(geometry, Left, Top, Width, Height, out closed) : [];
    }

    /// <summary>How many points the outline has: those a file lists, or what a preset one is drawn with.</summary>
    internal int NodeCount => Nodes(out _) is { Count: > 0 and var listed } ? listed : ShapeOutline.Count(Geometry, Width, Height);

    /// <summary>The points of an outline as they can be changed: a preset one gives those it is drawn with.</summary>
    internal List<OutlineNode> DrawnNodes(out bool closed)
    {
        var nodes = Nodes(out closed);
        return nodes.Count == 0 && Geometry is { } geometry ? ShapeOutline.Drawn(geometry, Left, Top, Width, Height, out closed) : nodes;
    }

    /// <summary>Gives the shape an outline of points on the sheet.</summary>
    internal void Reshape(IReadOnlyList<OutlineNode> nodes, bool closed) => Change(() =>
    {
        var (geometry, left, top, width, height) = ShapeOutline.Make(nodes, closed);
        Geometry?.ReplaceWith(geometry);
        Move(At(left), At(top), Whole(width), Whole(height), Rotation);
    });

    // ---- The order the objects lie in

    /// <summary>Lays the object over the next one that lies over it, or beneath the next one beneath.</summary>
    internal void Step(bool up) => Change(() =>
    {
        var moved = Anchor;
        var beside = up ? moved.ElementsAfterSelf().FirstOrDefault(Objects.DrawingAnchors.Is) : moved.ElementsBeforeSelf().LastOrDefault(Objects.DrawingAnchors.Is);
        if (beside == null)
            return;
        moved.Remove();
        if (up)
            beside.AddAfterSelf(moved);
        else
            beside.AddBeforeSelf(moved);
    });

    // ---- Texts

    /// <summary>Whether the object can have a text: a shape can, and a control with a caption the drawing has.</summary>
    internal bool HasWords => Kind == DrawingKind.Shape || Control?.HasWords == true;

    /// <summary>Changes the text of a control, which older versions have a second time.</summary>
    void ChangeCaption(Action change)
    {
        Change(change);
        Control?.RepeatWords();
    }

    /// <summary>The text of a shape, to read and to change with all its looks.</summary>
    internal DrawingText Words => new(Home.Workbook, () => Shape.Element(Xdr + "txBody"), () =>
    {
        if (Shape.Element(Xdr + "txBody") is { } there)
            return there;
        var body = new XElement(Xdr + "txBody", new XElement(A + "bodyPr", new XAttribute("vertOverflow", "clip"), new XAttribute("horzOverflow", "clip"), new XAttribute("rtlCol", "0"), new XAttribute("anchor", "t")),
            new XElement(A + "lstStyle"), new XElement(A + "p", new XElement(A + "pPr", new XAttribute("algn", "l")), new XElement(A + "endParaRPr", new XAttribute("lang", "en-US"), new XAttribute("sz", "1100"))));
        if (Shape.Element(Xdr + "style") is { } style)
            style.AddAfterSelf(body);
        else if (Shape.Element(Xdr + "spPr") is { } properties)
            properties.AddAfterSelf(body);
        else
            Shape.Add(body);
        return body;
    }, Kept is { Kind: Objects.KeptKind.Control } ? ChangeCaption : Change, () => Shape.Element(Xdr + "style")?.Element(A + "fontRef"));

    // ---- Styles

    internal int StyleNumber
    {
        get => HasFormats ? ShapeStyles.Number(Shape) : 0;
        set => Change(() => ShapeStyles.Apply(Shape, value));
    }

    internal void ApplyBackground(int number) => Change(() => ShapeStyles.ApplyBackground(Shape, number));

    /// <summary>What another shape looks like, taken over: fill, line, effects, depth, style, and the look of the letters.</summary>
    internal void TakeLook(ShapeModel look) => Change(() =>
    {
        if (Shape.Elements().FirstOrDefault(e => e.Name.LocalName == "spPr") is not { } own)
            return;
        own.Elements().Where(ShapeModel.IsLook).Remove();
        foreach (var part in look.Properties)
            Dml.Put(own, new XElement(part), Dml.ShapeOrder);
        Shape.Element(Xdr + "style")?.Remove();
        if (look.Style != null)
            own.AddAfterSelf(new XElement(look.Style));
        if (look.Letters == null || Kind != DrawingKind.Shape)
            return;
        var words = Words;
        foreach (var piece in words.Pieces(0, words.Length))
            DrawingText.MadeLook(piece).ReplaceWith(new XElement(DrawingText.Look(piece)!.Name, look.Letters.Attributes(), look.Letters.Elements()));
        if (words.Frame is { } frame && look.Frame != null)
            frame.ReplaceWith(new XElement(look.Frame));
    });

    internal ShapeModel Model => new(Shape);

    /// <summary>
    /// Makes the look of the shape that of all new ones (Set as Default Shape, Text Box or Line): its fill, line, effects, margins and letters. The workbook's theme keeps it for shapes, text boxes
    /// and lines apart, so that Excel goes by it as well as <see cref="Worksheet.AddShape"/>, <see cref="Worksheet.AddTextBox"/> and <see cref="Worksheet.AddLine"/> do.
    /// </summary>
    /// <exception cref="InvalidOperationException">The object is no shape: pictures, charts and groups have no such looks.</exception>
    public void SetAsDefault()
    {
        if (Kind is not (DrawingKind.Shape or DrawingKind.Connector))
            throw new InvalidOperationException("Only shapes, text boxes and lines give new ones their look.");
        var paragraph = Shape.Element(Xdr + "txBody")?.Element(A + "p");
        var letters = paragraph?.Elements().Select(e => e.Name.LocalName is "r" or "fld" ? e.Element(A + "rPr") : e.Name.LocalName == "endParaRPr" ? e : null).FirstOrDefault(e => e != null);
        // What names another part of the file, a picture or an address, does not go along.
        XElement? Kept(XElement? part) => part == null || part.DescendantsAndSelf().Any(e => e.Attributes().Any(a => a.Name.NamespaceName == Drawings.DrawingMarkup.OfficeRelationships)) ? null : new XElement(part);
        Home.Workbook.SetObjectDefault(new XElement(A + (Shape.Name.LocalName == "cxnSp" ? "lnDef" : IsTextBox ? "txDef" : "spDef"),
            new XElement(A + "spPr", Shape.Element(Xdr + "spPr")?.Elements().Where(ShapeModel.IsLook).Select(Kept)),
            Kept(Shape.Element(Xdr + "txBody")?.Element(A + "bodyPr")) ?? new XElement(A + "bodyPr"),
            new XElement(A + "lstStyle", paragraph == null ? null : new XElement(A + "defPPr", paragraph.Element(A + "pPr")?.Attributes(), paragraph.Element(A + "pPr")?.Elements().Where(e => e.Name.LocalName != "defRPr").Select(Kept),
                letters == null ? null : new XElement(A + "defRPr", letters.Attributes().Where(a => a.Name.LocalName is not ("lang" or "altLang" or "dirty" or "err" or "bmk")), letters.Elements().Select(Kept)))),
            Shape.Element(Xdr + "style") is { } style ? new XElement(A + "style", style.Elements()) : null));
    }

    /// <summary>Gives a new shape the look the workbook's theme says new ones have, where it says one.</summary>
    /// <param name="made">The shape.</param>
    /// <param name="book">The workbook.</param>
    /// <param name="isLine">Whether it is an arc, a bracket or an open outline, which look as lines do (measured).</param>
    internal static XElement Dressed(XElement made, Workbook book, bool isLine = false)
    {
        var isBox = made.Elements().FirstOrDefault()?.Element(Xdr + "cNvSpPr") is { } box && SheetSections.Flag(box, "txBox", false);
        if (book.ObjectDefault(isLine || made.Name.LocalName == "cxnSp" ? "lnDef" : isBox ? "txDef" : "spDef") is not { } look || made.Element(Xdr + "spPr") is not { } own)
            return made;
        own.Elements().Where(ShapeModel.IsLook).Remove();
        foreach (var part in look.Element(A + "spPr")?.Elements().Where(e => ShapeModel.IsLook(e) && e.Name.LocalName != "blipFill") ?? [])
            Dml.Put(own, new XElement(part), Dml.ShapeOrder);
        if (look.Element(A + "style") is { } style)
        {
            made.Element(Xdr + "style")?.Remove();
            own.AddAfterSelf(new XElement(Xdr + "style", style.Elements()));
        }
        if (made.Element(Xdr + "txBody") is not { } words || words.Element(A + "p") is not { } paragraph)
            return made;
        if (look.Element(A + "bodyPr") is { HasAttributes: true } frame && words.Element(A + "bodyPr") is { } had)
        {
            // A label stays as large as its text.
            var fits = had.Element(A + "spAutoFit");
            had.ReplaceWith(had = new XElement(frame));
            if (fits != null && had.Element(A + "spAutoFit") == null)
            {
                had.Elements().Where(e => e.Name.LocalName is "noAutofit" or "normAutofit").Remove();
                had.Add(new XElement(fits));
            }
        }
        if (look.Element(A + "lstStyle")?.Element(A + "defPPr") is { } lines)
        {
            paragraph.Element(A + "pPr")?.Remove();
            paragraph.AddFirst(new XElement(A + "pPr", lines.Attributes(), lines.Elements().Where(e => e.Name.LocalName != "defRPr")));
            if (lines.Element(A + "defRPr") is { } letters)
            {
                paragraph.Elements(A + "endParaRPr").Remove();
                paragraph.Add(new XElement(A + "endParaRPr", new XAttribute("lang", "en-US"), letters.Attributes(), letters.Elements()));
            }
        }
        return made;
    }

    // ---- Connectors

    /// <summary>The places of the object connectors dock at, on the sheet in points.</summary>
    internal IReadOnlyList<(double X, double Y, double Way)> Sites()
    {
        var geometry = Geometry ?? new XElement(A + "prstGeom", new XAttribute("prst", "rect"));
        var (left, top, width, height) = (Left, Top, Width, Height);
        var (across, down) = Flipped;
        var turned = Rotation * Math.PI / 180;
        return [.. ShapeOutline.Sites(geometry, width, height).Select(s =>
        {
            var (x, y) = ((across ? 0.5 - s.X : s.X - 0.5) * width, (down ? 0.5 - s.Y : s.Y - 0.5) * height);
            return (left + width / 2 + x * Math.Cos(turned) - y * Math.Sin(turned), top + height / 2 + x * Math.Sin(turned) + y * Math.Cos(turned), s.Way + Rotation);
        })];
    }

    XElement? Joint => Shape.Name.LocalName == "cxnSp" ? Shape.Elements().FirstOrDefault()?.Elements().FirstOrDefault(e => e.Name.LocalName == "cNvCxnSpPr") : null;

    /// <summary>Whether any connector of the sheet hangs on a shape: a quick look for those who move many.</summary>
    internal bool HasTies => Shape.Document?.Root is { } root && root.Descendants().Any(e => e.Name == A + "stCxn" || e.Name == A + "endCxn");

    /// <summary>What a connector hangs on at one end: the number of the object and the place there, from 0; null where it is loose.</summary>
    internal (int Number, int Site)? Tied(bool begins) =>
        Joint?.Element(A + (begins ? "stCxn" : "endCxn")) is { } end ? ((int)Dml.Number(end, "id", 0), (int)Dml.Number(end, "idx", 0)) : null;

    /// <summary>The two ends of a line or connector on the sheet, in points.</summary>
    internal ((double X, double Y) Begin, (double X, double Y) End) Ends
    {
        get
        {
            var (left, top, width, height) = (Left, Top, Width, Height);
            var (across, down) = Flipped;
            var turned = Rotation * Math.PI / 180;
            (double, double) At(double x, double y)
            {
                (x, y) = ((across ? 0.5 - x : x - 0.5) * width, (down ? 0.5 - y : y - 0.5) * height);
                return (left + width / 2 + x * Math.Cos(turned) - y * Math.Sin(turned), top + height / 2 + x * Math.Sin(turned) + y * Math.Cos(turned));
            }
            return (At(0, 0), At(1, 1));
        }
    }

    /// <summary>Hangs an end of a connector on an object, or lets it go with null; the line follows.</summary>
    internal void Tie(bool begins, SheetDrawing? to, int site) => Change(() =>
    {
        if (Joint is not { } joint)
            return;
        var name = begins ? "stCxn" : "endCxn";
        joint.Elements(A + name).Remove();
        if (to == null)
            return;
        var made = new XElement(A + name, new XAttribute("id", to.Number.ToString(CultureInfo.InvariantCulture)), new XAttribute("idx", site.ToString(CultureInfo.InvariantCulture)));
        if (begins && joint.Element(A + "endCxn") is { } other)
            other.AddBeforeSelf(made);
        else if ((joint.Element(A + "stCxn") ?? joint.Element(A + "cxnSpLocks")) is { } before)
            before.AddAfterSelf(made);
        else
            joint.AddFirst(made);
        var (from, end) = Ends;
        var sites = to.Sites();
        if (site < sites.Count)
        {
            var at = (sites[site].X, sites[site].Y);
            Span(begins ? at : from, begins ? end : at);
        }
    });

    /// <summary>
    /// Draws a bent or curved connector from one place to another that leaves both straight away: to the right (0), down (1), left (2) or up (3). Its outline begins to the right, so its box is turned by
    /// the first way, and the second one says in how many bends it gets there. Measured with a rectangle and an ellipse for all sixteen pairs (questions/vba/vbaexcel3/08-outlines); around a shape that
    /// stands in between it goes no way of its own, as Excel does.
    /// </summary>
    internal void Lead((double X, double Y) from, (double X, double Y) to, int way, int arrival) => Change(() =>
    {
        // How far it goes out before it turns.
        const double Out = 18;
        if (Transform is not { } transform || Geometry is not { } geometry)
            return;
        // Seen in the turned box, where the way out is to the right.
        var turned = way * Math.PI / 2;
        var (dx, dy) = (to.X - from.X, to.Y - from.Y);
        var (along, across) = (dx * Math.Cos(turned) + dy * Math.Sin(turned), dy * Math.Cos(turned) - dx * Math.Sin(turned));
        var bends = (string?)geometry.Attribute("prst") is { } name && name.StartsWith("curved", StringComparison.Ordinal) ? "curvedConnector" : "bentConnector";
        var parts = new List<double>();
        var apart = (arrival - way + 4) % 4;
        double Part(double distance, double whole) => Math.Abs(whole) < 1e-6 ? 0.5 : distance / whole;
        if (apart is 1 or 3)
        {
            // The end is reached from above or below.
            var side = apart == 1 ? 1 : -1;
            if (along > 0 && side * across < 0)
                bends += "2";
            else
            {
                bends += "4";
                parts.Add(along > 0 ? 0.5 : Part(Out, along));
                parts.Add(Part(across + side * Out, across));
            }
        }
        else if (apart == 0)
        {
            bends += "3";
            parts.Add(Part(Math.Max(0, along) + Out, along));
        }
        else if (along > 0)
        {
            bends += "3";
            parts.Add(0.5);
        }
        else
        {
            bends += "5";
            parts.AddRange([Part(Out, along), 0.5, Part(along - Out, along)]);
        }
        geometry.SetAttributeValue("prst", bends);
        geometry.Element(A + "avLst")?.Remove();
        geometry.AddFirst(new XElement(A + "avLst", parts.Select((part, i) =>
            new XElement(A + "gd", new XAttribute("name", $"adj{i + 1}"), new XAttribute("fmla", "val " + ((long)Math.Round(Math.Clamp(part, -1e4, 1e4) * 100000)).ToString(CultureInfo.InvariantCulture))))));

        var (width, height) = (Math.Abs(along), Math.Abs(across));
        var middle = ((from.X + to.X) / 2, (from.Y + to.Y) / 2);
        var (flipsAcross, flipsDown) = (along < 0, across < 0);
        // A turned box is always written mirrored, where need be turned the other way about (measured).
        if (way != 0 && !flipsAcross)
            (way, flipsAcross, flipsDown) = ((way + 2) % 4, true, !flipsDown);
        transform.SetAttributeValue("rot", null);
        transform.SetAttributeValue("flipH", flipsAcross ? "1" : null);
        transform.SetAttributeValue("flipV", flipsDown ? "1" : null);
        Move(At(middle.Item1 - width / 2), At(middle.Item2 - height / 2), Whole(width), Whole(height), way * 90);
    });

    /// <summary>Draws a line or connector from one place to another, in points.</summary>
    internal void Span((double X, double Y) from, (double X, double Y) to) => Change(() =>
    {
        if (Transform is not { } transform)
            return;
        transform.SetAttributeValue("rot", null);
        transform.SetAttributeValue("flipH", to.X < from.X ? "1" : null);
        transform.SetAttributeValue("flipV", to.Y < from.Y ? "1" : null);
        Move(At(Math.Min(from.X, to.X)), At(Math.Min(from.Y, to.Y)), Whole(Math.Abs(to.X - from.X)), Whole(Math.Abs(to.Y - from.Y)), 0);
    });
}

/// <summary>What a shape looks like, apart from what it is: to give it to another, or to new ones.</summary>
sealed class ShapeModel
{
    static readonly XNamespace A = Dml.A;

    public ShapeModel(XElement shape)
    {
        XElement? Named(string name) => shape.Elements().FirstOrDefault(e => e.Name.LocalName == name);
        Properties = [.. (Named("spPr")?.Elements().Where(IsLook) ?? []).Select(e => new XElement(e))];
        Style = Named("style") is { } style ? new XElement(style) : null;
        var body = Named("txBody");
        Frame = body?.Element(A + "bodyPr") is { } frame ? new XElement(frame) : null;
        var first = body?.Element(A + "p");
        Letters = (first?.Elements(A + "r").FirstOrDefault()?.Element(A + "rPr") ?? first?.Element(A + "endParaRPr")) is { } letters ? new XElement(letters) : null;
    }

    public static bool IsLook(XElement element) => Dml.IsFill(element) || element.Name.LocalName is "ln" or "effectLst" or "effectDag" or "scene3d" or "sp3d" or "extLst";

    public IReadOnlyList<XElement> Properties { get; }

    public XElement? Style { get; }

    public XElement? Frame { get; }

    public XElement? Letters { get; }
}
