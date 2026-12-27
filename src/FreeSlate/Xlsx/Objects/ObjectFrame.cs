using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Objects;

/// <summary>
/// The box of an object as it is before it is turned, how far it is turned about its middle, clockwise in degrees, and
/// whether it is turned over: in EMU of a sheet, of the space of a group, or in pixels.
/// </summary>
readonly record struct ObjectFrame(double X, double Y, double Width, double Height, double Turn = 0, bool Across = false, bool Down = false)
{
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";

    /// <summary>Whether an object turned so far lies more across than along: its width then takes the place of its height.</summary>
    public static bool Lies(double degrees) => ((degrees % 180 + 180) % 180) is >= 45 and < 135;

    /// <summary>The box the object stands in as Excel anchors it: its own, turned by a quarter where it lies across.</summary>
    public (double X, double Y, double Width, double Height) Box => Lies(Turn) ? (X + (Width - Height) / 2, Y + (Height - Width) / 2, Height, Width) : (X, Y, Width, Height);

    /// <summary>The edges of what the object covers as it is turned.</summary>
    public (double Left, double Top, double Right, double Bottom) Covers
    {
        get
        {
            var (sin, cos) = Math.SinCos(Turn * Math.PI / 180);
            var (x, y, across, down) = (X + Width / 2, Y + Height / 2, (Math.Abs(Width * cos) + Math.Abs(Height * sin)) / 2, (Math.Abs(Width * sin) + Math.Abs(Height * cos)) / 2);
            return (x - across, y - down, x + across, y + down);
        }
    }

    /// <summary>The frame of an object that stands in such a box.</summary>
    public static ObjectFrame In((double X, double Y, double Width, double Height) box, double turn, bool across, bool down)
    {
        var (x, y, width, height) = box;
        return Lies(turn) ? new(x + (width - height) / 2, y + (height - width) / 2, height, width, turn, across, down) : new(x, y, width, height, turn, across, down);
    }

    /// <summary>The element that has an object's place, size and turning; null for one that has none.</summary>
    public static XElement? Transform(XElement shape) => Model(shape) != null && DrawingInk.Older(shape) is { } picture ? Transform(picture)
        : shape.Name.LocalName is "graphicFrame" or "contentPart"
        ? shape.Elements().FirstOrDefault(e => e.Name.LocalName == "xfrm")
        : shape.Elements().FirstOrDefault(e => e.Name.LocalName is "spPr" or "grpSpPr")?.Element(A + "xfrm");

    /// <summary>The 3D model a frame shows; null for others. Its picture for programs that know no models says where it is (measured: the frame itself says it in groups only).</summary>
    public static XElement? Model(XElement shape) => shape.Name.LocalName == "graphicFrame"
        ? shape.Elements().LastOrDefault(e => e.Name.LocalName == "graphic")?.Elements().FirstOrDefault()?.Elements().FirstOrDefault(e => e.Name.LocalName == "model3d") : null;

    /// <summary>Has a 3D model say of its size and its turn in the plane what its picture says.</summary>
    public static void Settle(XElement shape)
    {
        if (Model(shape) is not { } model || Transform(shape) is not { } said || model.Elements().FirstOrDefault(e => e.Name.LocalName == "spPr")?.Element(A + "xfrm") is not { } own)
            return;
        own.ReplaceAttributes(said.Attributes());
        own.Element(A + "ext")?.ReplaceAttributes(said.Element(A + "ext")?.Attributes());
        if (shape.Elements().FirstOrDefault(e => e.Name.LocalName == "xfrm") is not { } frame)
            return;
        var member = shape.Ancestors().Any(e => e.Name.LocalName == "grpSp");
        frame.ReplaceAttributes(member ? said.Attributes() : null);
        frame.ReplaceNodes(member ? said.Elements() : [new XElement(A + "off", new XAttribute("x", 0), new XAttribute("y", 0)), new XElement(A + "ext", new XAttribute("cx", 0), new XAttribute("cy", 0))]);
    }

    static double Number(XElement? element, string name) => SheetSections.Number(element, name) is { } value && double.IsFinite(value) ? value : 0;

    /// <summary>What a member of a group says of itself, in the space of the group.</summary>
    public static ObjectFrame Of(XElement shape)
    {
        var transform = Transform(shape);
        var (off, ext) = (transform?.Element(A + "off"), transform?.Element(A + "ext"));
        return new(Number(off, "x"), Number(off, "y"), Math.Max(0, Number(ext, "cx")), Math.Max(0, Number(ext, "cy")), Number(transform, "rot") / 60000,
            transform != null && SheetSections.Flag(transform, "flipH", false), transform != null && SheetSections.Flag(transform, "flipV", false));
    }

    /// <summary>The space of a group its members' places count in: what lies over the group's box.</summary>
    static (double X, double Y, double Width, double Height) Space(XElement group)
    {
        var transform = Transform(group);
        var (off, ext) = (transform?.Element(A + "chOff") ?? transform?.Element(A + "off"), transform?.Element(A + "chExt") ?? transform?.Element(A + "ext"));
        return (Number(off, "x"), Number(off, "y"), Number(ext, "cx"), Number(ext, "cy"));
    }

    /// <summary>A turning and turning over about the middle of a group: where it puts a place in it.</summary>
    (double X, double Y) Out(double x, double y)
    {
        var (cx, cy) = (X + Width / 2, Y + Height / 2);
        var (dx, dy) = ((x - cx) * (Across ? -1 : 1), (y - cy) * (Down ? -1 : 1));
        var (sin, cos) = Math.SinCos(Turn * Math.PI / 180);
        return (cx + dx * cos - dy * sin, cy + dx * sin + dy * cos);
    }

    /// <summary>The place in a group that its turning puts at a place outside.</summary>
    (double X, double Y) Back(double x, double y)
    {
        var (cx, cy) = (X + Width / 2, Y + Height / 2);
        var (sin, cos) = Math.SinCos(Turn * Math.PI / 180);
        var (dx, dy) = ((x - cx) * cos + (y - cy) * sin, (y - cy) * cos - (x - cx) * sin);
        return (cx + dx * (Across ? -1 : 1), cy + dy * (Down ? -1 : 1));
    }

    /// <summary>A place as the object itself counts it, from its own corner on before it is turned.</summary>
    public (double X, double Y) Local(double x, double y)
    {
        var (inX, inY) = Back(x, y);
        return (inX - X, inY - Y);
    }

    static double Whole(double degrees) => (degrees % 360 + 360) % 360;

    /// <summary>
    /// The frame a member has outside its group, whose frame this is: its middle moved with the group, its size scaled (of
    /// one that lies across, the width as the group's height), its turning added to the group's.
    /// </summary>
    public ObjectFrame Out(XElement group, ObjectFrame member)
    {
        var (space, turned) = (Space(group), Lies(member.Turn));
        var (sx, sy) = (space.Width > 0 ? Width / space.Width : 1, space.Height > 0 ? Height / space.Height : 1);
        var (x, y) = Out(X + (member.X + member.Width / 2 - space.X) * sx, Y + (member.Y + member.Height / 2 - space.Y) * sy);
        var (width, height) = (member.Width * (turned ? sy : sx), member.Height * (turned ? sx : sy));
        return new(x - width / 2, y - height / 2, width, height, Whole(Turn + (Across != Down ? -member.Turn : member.Turn)), Across != member.Across, Down != member.Down);
    }

    /// <summary>What a member says of itself in the space of its group, whose frame this is, that has a frame outside.</summary>
    public ObjectFrame Into(XElement group, ObjectFrame outside)
    {
        var turn = Whole(Across != Down ? Turn - outside.Turn : outside.Turn - Turn);
        var (space, turned) = (Space(group), Lies(turn));
        var (sx, sy) = (space.Width > 0 && Width > 0 ? Width / space.Width : 1, space.Height > 0 && Height > 0 ? Height / space.Height : 1);
        var (x, y) = Back(outside.X + outside.Width / 2, outside.Y + outside.Height / 2);
        var (width, height) = (outside.Width / (turned ? sy : sx), outside.Height / (turned ? sx : sy));
        return new((x - X) / sx + space.X - width / 2, (y - Y) / sy + space.Y - height / 2, width, height, turn, Across != outside.Across, Down != outside.Down);
    }

    /// <summary>
    /// The frame a group has whose members no longer fill the space it had: as large as they need, turned as it was, about
    /// a middle that leaves each member where it is (measured: a group of 240 by 80 points turned by 30 degrees, a member
    /// of which was moved, came to 170.01, 21.96 with 266.78 by 60).
    /// </summary>
    /// <returns>That frame, and the space the members now fill.</returns>
    public (ObjectFrame Frame, (double X, double Y, double Width, double Height) Space) Fitted(XElement group, IEnumerable<ObjectFrame> members)
    {
        var (space, needed) = (Space(group), Around(members));
        var (sx, sy) = (space.Width > 0 ? Width / space.Width : 1, space.Height > 0 ? Height / space.Height : 1);
        var (width, height) = (needed.Width * sx, needed.Height * sy);
        var (x, y) = Out(X + (needed.X - space.X) * sx + width / 2, Y + (needed.Y - space.Y) * sy + height / 2);
        return (this with { X = x - width / 2, Y = y - height / 2, Width = width, Height = height }, needed);
    }

    /// <summary>What boxes of objects need together (measured: a group goes about the boxes its members have before they are turned).</summary>
    public static (double X, double Y, double Width, double Height) Around(IEnumerable<ObjectFrame> members)
    {
        var boxes = members.Select(m => m.Box).ToList();
        var (left, top) = (boxes.Min(b => b.X), boxes.Min(b => b.Y));
        return (left, top, boxes.Max(b => b.X + b.Width) - left, boxes.Max(b => b.Y + b.Height) - top);
    }

    /// <summary>Whether a place lies in the object as it is turned, or beside it by no more than a margin.</summary>
    public bool Holds(double x, double y, double margin)
    {
        var (inX, inY) = Back(x, y);
        return inX >= X - margin && inX < X + Width + margin && inY >= Y - margin && inY < Y + Height + margin;
    }

    /// <summary>Writes the frame into an object's transform, making one where the object has none.</summary>
    /// <param name="space">For a group the space its members' places count in.</param>
    public void Write(XElement shape, (double X, double Y, double Width, double Height)? space = null)
    {
        static string Emu(double value) => ((long)Math.Round(value)).ToString(CultureInfo.InvariantCulture);
        var transform = Transform(shape);
        if (transform == null)
        {
            var ns = shape.Name.Namespace;
            if (shape.Name.LocalName == "graphicFrame")
                shape.Elements().First().AddAfterSelf(transform = new XElement(ns + "xfrm"));
            else if (shape.Elements().FirstOrDefault(e => e.Name.LocalName is "spPr" or "grpSpPr") is { } properties)
                properties.AddFirst(transform = new XElement(A + "xfrm"));
            else
                return;
        }
        var had = Space(shape);
        transform.SetAttributeValue("rot", Math.Round(Turn * 60000) is var turned && turned == 0 ? null : Emu(turned));
        transform.SetAttributeValue("flipH", Across ? "1" : null);
        transform.SetAttributeValue("flipV", Down ? "1" : null);
        transform.Elements().Where(e => e.Name.LocalName is "off" or "ext" or "chOff" or "chExt").Remove();
        transform.AddFirst(new XElement(A + "off", new XAttribute("x", Emu(X)), new XAttribute("y", Emu(Y))), new XElement(A + "ext", new XAttribute("cx", Emu(Width)), new XAttribute("cy", Emu(Height))),
            shape.Name.LocalName != "grpSp" ? null : (space ?? had) is var (x, y, width, height)
                ? new object[] { new XElement(A + "chOff", new XAttribute("x", Emu(x)), new XAttribute("y", Emu(y))), new XElement(A + "chExt", new XAttribute("cx", Emu(width)), new XAttribute("cy", Emu(height))) } : null);
        Settle(shape);
    }
}
