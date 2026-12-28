using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;

namespace FreeSlate.Xlsx;

// Groups: objects that move, grow and turn as one. A member is an object like any other, with a name, a look, a text, a
// macro and a link of its own; its place is told on the sheet, not in the group.
public sealed partial class SheetDrawing
{
    readonly SheetDrawing? parent;

    /// <summary>A member of a group: the object with this id among those right in it, the nth of several with the same.</summary>
    SheetDrawing(SheetDrawing parent, XElement shape, int nth)
    {
        Home = parent.Home;
        part = parent.part;
        anchor = parent.anchor;
        this.parent = parent;
        this.nth = nth;
        id = IdOf(shape);
        if (SheetObjects.StandsFor(shape) is > 0 and var number && Home.Objects.Find(number) != null)
            stands = number;
    }

    static string IdOf(XElement shape) => (string?)NamedOf(shape)?.Attribute("id") ?? "";

    /// <summary>The number the object has among those of its drawing; of one that was made by its copy in the VML the number of that, which both have.</summary>
    internal string ShapeId => id.Length > 0 || stands == 0 ? id : stands.ToString(System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>The objects right in a group, each as newer versions of Excel have it.</summary>
    internal static IEnumerable<XElement> Held(XElement group)
    {
        foreach (var child in group.Elements())
        {
            if (IsObject(child))
                yield return child;
            else if (child.Name == MarkupCompatibility.Mc + "AlternateContent" && child.Elements().SelectMany(b => b.Elements()).FirstOrDefault(IsObject) is { } newer)
                yield return newer;
        }
    }

    /// <summary>All objects a group holds, those of the groups in it in their place: the order they lie in.</summary>
    internal static IEnumerable<XElement> Leaves(XElement group, int depth = 0)
    {
        foreach (var shape in Held(group))
        {
            if (shape.Name.LocalName != "grpSp" || depth > 50)
                yield return shape;
            else
            {
                foreach (var inner in Leaves(shape, depth + 1))
                    yield return inner;
            }
        }
    }

    /// <summary>The group the object belongs to; null for one that stands on the sheet itself.</summary>
    public SheetDrawing? Parent => parent;

    /// <summary>What a group holds, the lower objects first, a group in it as one with members of its own; empty for other objects.</summary>
    public IReadOnlyList<SheetDrawing> Members
    {
        get
        {
            if (Kept != null && parent == null || Shape is var shape && shape.Name.LocalName != "grpSp")
                return [];
            return [.. MembersOf(shape).Select(m => m.Member)];
        }
    }

    IEnumerable<(SheetDrawing Member, XElement Shape)> MembersOf(XElement group)
    {
        var seen = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (var shape in Held(group))
        {
            var id = IdOf(shape);
            var nth = seen.GetValueOrDefault(id);
            seen[id] = nth + 1;
            yield return (new SheetDrawing(this, shape, nth), shape);
        }
    }

    /// <summary>All objects a group holds, those of the groups in it in their place.</summary>
    internal IEnumerable<SheetDrawing> AllMembers => Members.SelectMany(m => m.Shape.Name.LocalName == "grpSp" ? m.AllMembers : [m]);

    /// <summary>Whether another names the same object.</summary>
    internal bool IsSame(SheetDrawing other) =>
        ReferenceEquals(Home, other.Home) && stands == other.stands
        && (stands != 0 || id == other.id && nth == other.nth && (parent == null ? other.parent == null : other.parent != null && parent.IsSame(other.parent)));

    /// <summary>
    /// What a place meets of the object, shown in a box of pixels: the object itself, of a group the member that lies
    /// uppermost there; null where the place goes by it to what lies beneath.
    /// </summary>
    /// <param name="zoom">How many of the pixels one at 100 percent is.</param>
    /// <param name="among">Which of what a group holds counts, by the order it lies in; null for all of it.</param>
    internal SheetDrawing? At((double X, double Y, double Width, double Height) box, double x, double y, double zoom, (int First, int End)? among = null)
    {
        var shape = Shape;
        var own = Transform != null ? ObjectFrame.Of(shape) : default;
        var frame = ObjectFrame.In(box, own.Turn, own.Across, own.Down);
        // The kept picture of an embedded file or a line to sign on is met as any picture, whatever stands for it in the drawing.
        if (Kept != null)
            return frame.Holds(x, y, ShapeHits.Reach) ? this : null;
        if (shape.Name.LocalName != "grpSp")
            return ShapeHits.Meets(shape, frame, x, y, zoom) ? this : null;
        var held = Leaves(shape, frame, false, 0).ToList();
        var (first, end) = among ?? (0, held.Count);
        for (var i = Math.Min(end, held.Count) - 1; i >= first; i--)
        {
            // Controls and embedded objects are drawn on their own, and met so.
            if (!held[i].Hidden && held[i].Member.stands == 0 && ShapeHits.Meets(held[i].Shape, held[i].Frame, x, y, zoom))
                return held[i].Member;
        }
        return null;
    }

    /// <summary>All objects a group holds that is shown in a frame, in the order they lie, where each lies and whether it is hidden, itself or with the group it is in.</summary>
    IEnumerable<(SheetDrawing Member, XElement Shape, ObjectFrame Frame, bool Hidden)> Leaves(XElement group, ObjectFrame frame, bool hidden, int depth)
    {
        foreach (var (member, shape) in MembersOf(group))
        {
            var (at, gone) = (frame.Out(group, ObjectFrame.Of(shape)), hidden || SheetSections.Flag(NamedOf(shape), "hidden", false));
            if (shape.Name.LocalName != "grpSp" || depth > 50)
                yield return (member, shape, at, gone);
            else
            {
                foreach (var inner in member.Leaves(shape, at, gone, depth + 1))
                    yield return inner;
            }
        }
    }

    /// <summary>The object's frame on the sheet, in EMU.</summary>
    internal ObjectFrame Frame(DrawingEdits.Geometry geometry) => Frame(Outermost.Box(geometry));

    /// <summary>The object's frame where it is shown, or for a member of a group where the outermost group is, in such a box.</summary>
    internal ObjectFrame Frame((double X, double Y, double Width, double Height) box)
    {
        if (parent != null)
            return parent.Frame(box).Out(parent.Shape, ObjectFrame.Of(Shape));
        var own = Transform != null ? ObjectFrame.Of(Shape) : default;
        return ObjectFrame.In(box, own.Turn, own.Across, own.Down);
    }

    SheetDrawing Outermost => parent?.Outermost ?? this;

    /// <summary>Gives a member a frame on the sheet; its group goes about what it holds as it does in Excel.</summary>
    void Move(ObjectFrame frame, DrawingEdits.Geometry geometry)
    {
        parent!.Frame(geometry).Into(parent.Shape, frame).Write(Shape);
        parent.Fit(geometry);
        Reseat(geometry);
    }

    /// <summary>Lets a group be as large as what it holds, and those it is in.</summary>
    void Fit(DrawingEdits.Geometry geometry)
    {
        var (frame, space) = Frame(geometry).Fitted(Shape, Held(Shape).Select(ObjectFrame.Of));
        if (parent != null)
        {
            parent.Frame(geometry).Into(parent.Shape, frame).Write(Shape, space);
            parent.Fit(geometry);
            return;
        }
        frame.Write(Shape, space);
        Seat(Whole(frame.Box), Placement);
    }

    /// <summary>What a member of a group stands in there: itself, or the alternative it is a branch of.</summary>
    static XElement Alternative(XElement shape) => shape.Parent is { Parent: { } alternate } && alternate.Name == MarkupCompatibility.Mc + "AlternateContent" ? alternate : shape;

    /// <summary>Takes a member off its group and the sheet. A group with one object left is none any more: that stands on the sheet itself.</summary>
    void Leave()
    {
        var (group, kept) = (parent!, Kept);
        Home.RemoveMarkup(part, Alternative(Shape));
        if (kept != null)
            Home.RemoveKept(kept);
        if (Held(group.Shape).Count() == 1)
            group.Dissolve();
        else
            group.Fit(new DrawingEdits.Geometry(Sheet));
        Home.Workbook.Parts.Write(part, Home.Workbook.Parts.Read(part));
    }

    /// <summary>Puts what a group holds in its place: on the sheet, or in the group it is in.</summary>
    void Dissolve()
    {
        if (parent == null)
        {
            Ungroup();
            return;
        }
        var geometry = new DrawingEdits.Geometry(Sheet);
        var (own, shape) = (ObjectFrame.Of(Shape), Shape);
        foreach (var held in Held(shape).ToList())
            own.Out(shape, ObjectFrame.Of(held)).Write(held, SpaceOf(held));
        Alternative(shape).ReplaceWith(Held(shape).Select(Alternative).ToArray<object>());
        parent.Fit(geometry);
    }

    static (long X, long Y, long Width, long Height) Whole((double X, double Y, double Width, double Height) box) =>
        ((long)Math.Round(box.X), (long)Math.Round(box.Y), (long)Math.Round(box.Width), (long)Math.Round(box.Height));

    /// <summary>Puts the controls in a group where the group now has them: their places stand in other parts too.</summary>
    void Reseat(DrawingEdits.Geometry geometry)
    {
        var moved = new List<KeptObject>();
        foreach (var one in stands != 0 ? [this] : AllMembers)
        {
            if (one is not { parent: not null, Kept: { } kept })
                continue;
            var (x, y, width, height) = Whole(one.Frame(geometry).Box);
            kept.Seat(new Corner(geometry.Marker(Math.Max(0, x), Math.Max(0, y))), new Corner(geometry.Marker(Math.Max(0, x) + width, Math.Max(0, y) + height)), kept.Corners()!.Value.Placement, geometry);
            moved.Add(kept);
        }
        SheetObjects.Save(Home, moved);
    }

    /// <summary>
    /// Takes the group apart (Shapes.Ungroup): what it held stands on the sheet itself, where it was, and moves and
    /// grows with its cells. A group within stays one.
    /// </summary>
    public IReadOnlyList<SheetDrawing> Ungroup()
    {
        if (Kind != DrawingKind.Group)
            throw new InvalidOperationException("Only a group can be taken apart.");
        if (parent != null)
            throw new InvalidOperationException("A group within a group is taken apart after that one.");
        Home.Drawable();
        var geometry = new DrawingEdits.Geometry(Sheet);
        var group = Frame(geometry);
        var whole = DrawingAnchors.Whole(Anchor);
        var controls = AllMembers.Select(m => m.Kept).OfType<KeptObject>().ToDictionary(k => k.Id);
        var made = new List<XElement>();
        foreach (var shape in Held(Shape).ToList())
        {
            var frame = group.Out(Shape, ObjectFrame.Of(shape));
            // What stands in an alternative within the group takes that with it, but for one that has nothing for older
            // versions (a picture of cells): there the anchor is what stands in it.
            var one = Alternative(shape);
            if (!one.Elements(MarkupCompatibility.Mc + "Fallback").Elements().Any())
                one = shape;
            var other = new XElement(one);
            foreach (var copy in one == shape ? [other] : other.Elements().SelectMany(b => b.Elements()).Where(IsObject))
                frame.Write(copy, SpaceOf(copy));
            if (shape.Name.LocalName != "grpSp")
                DrawingInk.Name(other, grouped: false);
            // A control goes on moving with its cells as it did before (measured), all else moves and grows with them.
            var placement = controls.TryGetValue(SheetObjects.StandsFor(shape), out var control) ? control.Corners()!.Value.Placement : DrawingPlacement.MoveAndSize;
            made.Add(Anchored(Home, [other], Whole(frame.Box), geometry, placement));
        }
        var first = Index;
        whole.ReplaceWith(made.ToArray<object>());
        Home.Workbook.Parts.Write(part, Home.Workbook.Parts.Read(part));
        return [.. Home.Drawings.Skip(first).Take(made.Count)];
    }

    static (double, double, double, double)? SpaceOf(XElement shape)
    {
        if (shape.Name.LocalName != "grpSp" || ObjectFrame.Transform(shape) is not { } transform)
            return null;
        double Number(string element, string name) => SheetSections.Number(transform.Elements().FirstOrDefault(e => e.Name.LocalName == element), name) ?? 0;
        return transform.Elements().Any(e => e.Name.LocalName == "chExt") ? (Number("chOff", "x"), Number("chOff", "y"), Number("chExt", "cx"), Number("chExt", "cy")) : (Number("off", "x"), Number("off", "y"), Number("ext", "cx"), Number("ext", "cy"));
    }

    /// <summary>
    /// An anchor that holds an object at a place. That of a control, of a group with one in it and of a picture of cells
    /// stands in an alternative that versions before 2010 leave out: they have such an object from the VML.
    /// </summary>
    internal static XElement Anchored(Worksheet home, XElement[] held, (long X, long Y, long Width, long Height) box, DrawingEdits.Geometry geometry, DrawingPlacement placement)
    {
        if (home.Canvas is { } canvas)
            return canvas.Anchor(held, box, placement);
        var anchor = new XElement(Xdr + "twoCellAnchor", placement switch { DrawingPlacement.Move => new XAttribute("editAs", "oneCell"), DrawingPlacement.Fixed => new XAttribute("editAs", "absolute"), _ => null },
            Corner("from", geometry.Marker(Math.Max(0, box.X), Math.Max(0, box.Y))), Corner("to", geometry.Marker(Math.Max(0, box.X) + box.Width, Math.Max(0, box.Y) + box.Height)), held, new XElement(Xdr + "clientData"));
        return held.Any(h => Painting.LivePictures.Camera(h) != null || h.DescendantsAndSelf().Any(e => e.Name.LocalName == "compatExt")) ? Newer(anchor) : anchor;
    }

    /// <summary>An alternative that has something for newer versions of Excel, and nothing for those before 2010.</summary>
    internal static XElement Newer(XElement held) =>
        new(MarkupCompatibility.Mc + "AlternateContent", new XAttribute(XNamespace.Xmlns + "mc", MarkupCompatibility.Mc.NamespaceName),
            new XElement(MarkupCompatibility.Mc + "Choice", new XAttribute(XNamespace.Xmlns + "a14", Painting.LivePictures.A14.NamespaceName), new XAttribute("Requires", "a14"), held),
            new XElement(MarkupCompatibility.Mc + "Fallback"));

    /// <summary>
    /// Makes a group of objects of a sheet: as large as the boxes they have before they are turned need together, in the
    /// place of the uppermost of them, the lower ones taken out from beneath what lay between (measured).
    /// </summary>
    internal static SheetDrawing Join(Worksheet sheet, string part, IReadOnlyList<SheetDrawing> held)
    {
        var geometry = new DrawingEdits.Geometry(sheet.Ground);
        var frames = held.Select(d => d.Frame(geometry)).ToList();
        var members = new List<XElement>();
        for (var i = 0; i < held.Count; i++)
        {
            var one = Alternative(held[i].Shape);
            var copy = new XElement(one);
            foreach (var shape in IsObject(copy) ? [copy] : copy.Elements().SelectMany(b => b.Elements()).Where(IsObject))
                frames[i].Write(shape, SpaceOf(shape));
            DrawingInk.Name(copy, grouped: true);
            // In a group it is the picture of cells alone that older versions leave out.
            members.Add(Painting.LivePictures.Camera(copy) != null ? Newer(copy) : copy);
        }
        var document = sheet.Workbook.Parts.Read(part);
        var root = document.Root!;
        var id = sheet.NextShape(root);
        var box = Whole(ObjectFrame.Around(frames));
        var group = new XElement(Xdr + "grpSp",
            new XElement(Xdr + "nvGrpSpPr", new XElement(Xdr + "cNvPr", new XAttribute("id", id), new XAttribute("name", $"{Drawings.ObjectNames.Group(sheet.Workbook.Culture)} {(id - 1).ToString(CultureInfo.InvariantCulture)}")), new XElement(Xdr + "cNvGrpSpPr")),
            new XElement(Xdr + "grpSpPr"), members);
        new ObjectFrame(box.X, box.Y, box.Width, box.Height).Write(group, (box.X, box.Y, box.Width, box.Height));
        var places = held.Select(d => DrawingAnchors.Whole(d.Anchor)).ToList();
        foreach (var lower in places.SkipLast(1))
            lower.Remove();
        places[^1].ReplaceWith(Anchored(sheet, [group], box, geometry, DrawingPlacement.MoveAndSize));
        sheet.Workbook.Parts.Write(part, document);
        sheet.Touch();
        return sheet.Drawings.First(d => d.stands == 0 && d.id == id.ToString(CultureInfo.InvariantCulture));
    }
}
