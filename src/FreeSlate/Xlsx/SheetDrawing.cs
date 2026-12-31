using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Shapes;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

/// <summary>What an object on a sheet is.</summary>
public enum DrawingKind
{
    Picture,
    Chart,
    /// <summary>A shape or a text box.</summary>
    Shape,
    Connector,
    Group,
    /// <summary>Anything else a sheet can hold: it is kept, and can be moved.</summary>
    Other,
    /// <summary>A form control: a button, a check box, a list and so on (<see cref="SheetDrawing.Control"/>).</summary>
    Control,
    /// <summary>An ActiveX control, shown by the picture the file keeps of it (<see cref="SheetDrawing.ActiveX"/>).</summary>
    ActiveX,
    /// <summary>A file of another program, embedded or linked, shown by the picture that program made of it (<see cref="SheetDrawing.Embedded"/>).</summary>
    Embedded,
    /// <summary>Handwriting, drawn with a pen (<see cref="SheetDrawing.Ink"/>).</summary>
    Ink,
    /// <summary>A slicer (<see cref="SheetDrawing.Slicer"/>).</summary>
    Slicer,
    /// <summary>A timeline (<see cref="SheetDrawing.Timeline"/>).</summary>
    Timeline,
    /// <summary>A 3D model (<see cref="SheetDrawing.Model3D"/>).</summary>
    Model3D,
    /// <summary>A SmartArt diagram (<see cref="SheetDrawing.SmartArt"/>).</summary>
    SmartArt,
}

/// <summary>What becomes of an object when the cells beneath it move or change their size.</summary>
public enum DrawingPlacement
{
    MoveAndSize,
    /// <summary>It moves with its first cell and keeps its size.</summary>
    Move,
    /// <summary>It stays where it is.</summary>
    Fixed,
}

/// <summary>
/// An object on a sheet: a picture, a chart, a shape. Places and sizes are in points (a pixel at 100 percent is three
/// quarters of one), counted from the sheet's first corner. A shape drawn in a chart is one too (<see cref="InChart"/>):
/// its places are counted from the chart's corner.
/// </summary>
public sealed partial class SheetDrawing
{
    static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const double Emu = 12700;

    readonly string part;
    readonly string id;
    readonly int nth;
    XElement anchor;

    /// <param name="nth">How many objects before it have the same id, which some files give several.</param>
    internal SheetDrawing(Worksheet sheet, string part, XElement anchor, int nth = 0)
    {
        Home = sheet;
        this.part = part;
        this.anchor = anchor;
        this.nth = nth;
        id = Id(anchor);
        if (SheetObjects.Stands(anchor) is > 0 and var shape && sheet.Objects.Find(shape) != null)
            stands = shape;
    }

    internal static string Id(XElement anchor) => Object(anchor) is { } shape ? IdOf(shape) : "";

    static bool IsObject(XElement element) => element.Name.LocalName is "sp" or "pic" or "graphicFrame" or "grpSp" or "cxnSp" or "contentPart";

    static XElement? Object(XElement anchor) => anchor.Elements().FirstOrDefault(IsObject)
        // An object newer versions know stands beside what older ones show for it.
        ?? anchor.Elements().FirstOrDefault(e => e.Name.LocalName == "AlternateContent")?.Elements().FirstOrDefault(e => e.Name.LocalName == "Choice")?.Elements().FirstOrDefault();

    static XElement? NamedOf(XElement shape) => shape.Elements().FirstOrDefault()?.Elements().FirstOrDefault(e => e.Name.LocalName == "cNvPr");

    /// <summary>The sheet the object is on; of one drawn in a chart the one the chart is on.</summary>
    public Worksheet Sheet => Home.Ground;

    /// <summary>The chart the object is drawn in (<see cref="Chart.Shapes"/>); null for one that stands on the sheet itself.</summary>
    public Chart? InChart => Home.Canvas?.Chart.Chart;

    /// <summary>What the object stands on: its sheet, or the sheet of a chart's shapes.</summary>
    internal Worksheet Home { get; }

    /// <summary>The object's element in the drawing as it is now: found again where the drawing was read anew.</summary>
    XElement Anchor
    {
        get
        {
            if (parent != null)
                return parent.Anchor;
            if (Kept is { } kept)
                return kept.Anchor;
            if (Home.DrawingPart is not { } at || at != part)
                throw new InvalidOperationException("The object was deleted.");
            var root = Home.Workbook.Parts.Read(part).Root!;
            if (DrawingAnchors.Whole(anchor).Parent != root)
                anchor = DrawingAnchors.Of(root).Where(e => Id(e) == id).ElementAtOrDefault(nth) ?? throw new InvalidOperationException("The object was deleted.");
            return anchor;
        }
    }

    /// <summary>Where the object stands among those of its sheet (Worksheet.Drawings).</summary>
    internal int Index => Home.IndexOf(Anchor, stands);

    XElement Shape => (parent != null ? Held(parent.Shape).Where(e => IdOf(e) == id).ElementAtOrDefault(nth) : Object(Anchor)) ?? throw new InvalidOperationException("The object was deleted.");

    /// <summary>The part of the drawing the object stands in.</summary>
    internal string Part => part;

    /// <summary>What names the object. A damaged file may lack it: the object has no name then, and keeps none it is given.</summary>
    XElement Named => NamedOf(Shape) ?? new XElement(Xdr + "cNvPr");

    /// <summary>What names the object, and what names the picture older versions of Excel show in its place.</summary>
    IEnumerable<XElement> Everywhere => DrawingInk.Older(Shape) is { } older && NamedOf(older) is { } named ? [Named, named] : [Named];

    /// <summary>Changes the object's element in the drawing itself.</summary>
    internal void Edit(Action<XElement> change) => Change(() => change(Shape));

    void Change(Action change)
    {
        Home.Drawable();
        if (Kept is { } kept)
        {
            change();
            if (kept.Shape is { } shape && (kept.Kind == KeptKind.Embedded || kept.ControlKind is ControlKind.CheckBox or ControlKind.OptionButton) && LegacyColors.Write(kept.Stand ?? kept.Anchor, shape, Home.Workbook, said: kept.Kind == KeptKind.Embedded))
                kept.Changed("legacy");
            kept.Changed("drawing");
            kept.Write();
            Home.MarkGroups(kept.ControlKind);
            return;
        }
        change();
        Home.Workbook.Parts.Write(part, Home.Workbook.Parts.Read(part));
    }

    public DrawingKind Kind => Kept?.Kind switch { KeptKind.Control => DrawingKind.Control, KeptKind.ActiveX => DrawingKind.ActiveX, KeptKind.Embedded => DrawingKind.Embedded, KeptKind.Picture => DrawingKind.Picture, _ => ShapeKind };

    DrawingKind ShapeKind => Shape.Name.LocalName switch
    {
        "pic" => DrawingKind.Picture,
        "sp" => DrawingKind.Shape,
        "cxnSp" => DrawingKind.Connector,
        "grpSp" => DrawingKind.Group,
        "contentPart" when DrawingInk.PartOf(Home.Workbook, part, Shape) != null => DrawingKind.Ink,
        "graphicFrame" when Data()?.Attribute("uri")?.Value.Contains("/chart", StringComparison.Ordinal) == true => DrawingKind.Chart,
        "graphicFrame" when SlicerName != null => DrawingKind.Slicer,
        "graphicFrame" when TimelineName != null => DrawingKind.Timeline,
        "graphicFrame" when ModelPart != null => DrawingKind.Model3D,
        "graphicFrame" when IsSmartArt => DrawingKind.SmartArt,
        _ => DrawingKind.Other,
    };

    XElement? Data() => Shape.Descendants(A + "graphicData").FirstOrDefault();

    /// <summary>The object's name, as Excel's name box shows it.</summary>
    public string Name
    {
        get => (string?)Named.Attribute("name") ?? "";
        set
        {
            ArgumentException.ThrowIfNullOrWhiteSpace(value);
            // A slicer and its object have one name.
            if (Slicer is { } slicer)
                slicer.Name = value;
            else if (Timeline is { } timeline)
                timeline.Name = value;
            else
            {
                Change(() =>
                {
                    foreach (var named in Everywhere)
                        named.SetAttributeValue("name", value);
                    Kept?.Rename(value);
                });
            }
        }
    }

    /// <summary>What a screen reader says in the object's place; empty for nothing.</summary>
    public string Description
    {
        get => Kept is { } kept ? kept.Description : (string?)Named.Attribute("descr") ?? "";
        set => Change(() =>
        {
            var said = string.IsNullOrEmpty(value) ? null : value;
            if (Kept is { } kept)
                kept.Describe(said);
            else
            {
                foreach (var named in Everywhere)
                    named.SetAttributeValue("descr", said);
            }
        });
    }

    public bool Hidden
    {
        get => Kept is { } kept ? kept.Hidden : SheetSections.Flag(Named, "hidden", false);
        set => Change(() =>
        {
            if (Kept is { } kept)
                kept.Hide(value);
            else
            {
                foreach (var named in Everywhere)
                    SheetSections.Flag(named, "hidden", value, false);
            }
        });
    }

    XElement Client => Said ?? throw new InvalidOperationException("The object was deleted.");

    /// <summary>What the file says of printing and locking; a damaged one may leave it out, the usual holds then.</summary>
    XElement? Said => Anchor.Element(Xdr + "clientData");

    /// <summary>Whether the object is printed with its sheet. One drawn in a chart always is, as a file cannot say otherwise.</summary>
    public bool Prints
    {
        get => Kept?.Prints ?? (Said is not { } said || SheetSections.Flag(said, "fPrintsWithSheet", true));
        set => Change(() =>
        {
            // The hidden shape of a control in the drawing goes on saying what it did (measured).
            if (Kept is { } kept)
                kept.Set("print", value ? null : "0", "PrintObject", value ? null : "False");
            else if (Home.Canvas == null)
                SheetSections.Flag(Client, "fPrintsWithSheet", value, true);
        });
    }

    /// <summary>Whether the object cannot be changed while the sheet and its objects are protected. One drawn in a chart always is locked: setting it changes nothing, as in Excel (measured).</summary>
    public bool Locked
    {
        get => Kept?.Locked ?? (Said is not { } said || SheetSections.Flag(said, "fLocksWithSheet", true));
        set
        {
            if (parent != null)
                throw new InvalidOperationException("A member of a group is locked with its group.");
            Change(() =>
            {
                if (Kept is { } kept)
                    kept.Set("locked", value ? null : "0", "Locked", value ? null : "False");
                else if (Home.Canvas == null)
                    SheetSections.Flag(Client, "fLocksWithSheet", value, true);
            });
        }
    }

    /// <summary>
    /// What becomes of the object when the cells beneath it change; of one drawn in a chart, when the chart gets another size: it grows with it, or keeps its size
    /// (<see cref="DrawingPlacement.Move"/>, which <see cref="DrawingPlacement.Fixed"/> is there, too).
    /// </summary>
    public DrawingPlacement Placement
    {
        get => parent != null ? parent.Placement : Kept?.Corners() is { } kept ? kept.Placement : Anchor.Name.LocalName switch
        {
            "oneCellAnchor" or "absSizeAnchor" => DrawingPlacement.Move,
            "absoluteAnchor" => DrawingPlacement.Fixed,
            _ => (string?)Anchor.Attribute("editAs") switch { "oneCell" => DrawingPlacement.Move, "absolute" => DrawingPlacement.Fixed, _ => DrawingPlacement.MoveAndSize },
        };
        set
        {
            if (parent != null)
                throw new InvalidOperationException("A member of a group goes with its group.");
            Change(() => Seat(Box(DrawingEdits.Geometry.Of(Sheet)), value));
        }
    }

    /// <summary>The object's place on the sheet in EMU: that of the box around it as it lies there turned.</summary>
    (long X, long Y, long Width, long Height) Box(DrawingEdits.Geometry geometry)
    {
        if (Home.Canvas is { } canvas)
            return canvas.Box(Anchor);
        var corners = Kept?.Corners();
        var from = corners?.From.Marker ?? DrawingEdits.Marker(Anchor, "from");
        var to = corners?.To.Marker ?? DrawingEdits.Marker(Anchor, "to");
        static long Number(XElement? element, string name) => (long)(SheetSections.Number(element, name) ?? 0);
        var ext = Anchor.Element(Xdr + "ext");
        var (x, y) = from is { } first ? geometry.Place(first) : (Number(Anchor.Element(Xdr + "pos"), "x"), Number(Anchor.Element(Xdr + "pos"), "y"));
        if (to is { } last)
        {
            var (right, bottom) = geometry.Place(last);
            return (x, y, Math.Max(0, right - x), Math.Max(0, bottom - y));
        }
        return (x, y, Number(ext, "cx"), Number(ext, "cy"));
    }

    /// <summary>Anchors the object by two cells at a place, in the way of its placement.</summary>
    void Seat((long X, long Y, long Width, long Height) box, DrawingPlacement placement)
    {
        if (Home.Canvas is { } canvas)
        {
            var seated = canvas.Anchor(ChartCanvas.Held(Anchor), box, placement);
            Anchor.ReplaceWith(seated);
            anchor = seated;
            return;
        }
        var geometry = DrawingEdits.Geometry.Of(Sheet);
        var (from, to) = (geometry.Marker(Math.Max(0, box.X), Math.Max(0, box.Y)), geometry.Marker(Math.Max(0, box.X) + box.Width, Math.Max(0, box.Y) + box.Height));
        if (Kept is { } kept)
        {
            if (kept.ControlKind is { } kind && placement == Placement)
            {
                box = ControlSizes.Sized(kind, box, Box(geometry));
                from = geometry.Marker(Math.Max(0, box.X), Math.Max(0, box.Y));
                to = geometry.Marker(Math.Max(0, box.X) + box.Width, Math.Max(0, box.Y) + box.Height);
            }
            kept.Seat(new Corner(from), new Corner(to), placement, geometry);
            if (kept.Kind == KeptKind.ActiveX)
                ActiveX!.Sized();
            return;
        }
        // What older versions of Excel show in the object's place goes with it.
        foreach (var other in DrawingAnchors.Others(Anchor))
            Seat(other, from, to, placement);
        anchor = Seat(Anchor, from, to, placement);
        Refit(anchor, box);
    }

    static XElement Seat(XElement old, (int, long, int, long) from, (int, long, int, long) to, DrawingPlacement placement)
    {
        var made = new XElement(Xdr + "twoCellAnchor", placement switch { DrawingPlacement.Move => new XAttribute("editAs", "oneCell"), DrawingPlacement.Fixed => new XAttribute("editAs", "absolute"), _ => null },
            Corner("from", from), Corner("to", to), old.Elements().Where(e => e.Name.LocalName is not ("from" or "to" or "pos" or "ext")));
        old.ReplaceWith(made);
        return made;
    }

    /// <summary>Has an object that goes with its cells end at a place in one of them, whatever size it has there.</summary>
    internal void EndAt((int Column, long ColumnOffset, int Row, long RowOffset) marker)
    {
        if (parent == null && Kept == null && Anchor.Element(Xdr + "to") is { } to)
            Change(() => to.ReplaceWith(Corner("to", marker)));
    }

    internal static XElement Corner(string name, (int Column, long ColumnOffset, int Row, long RowOffset) marker)
    {
        static string Text(long value) => value.ToString(CultureInfo.InvariantCulture);
        return new XElement(Xdr + name, new XElement(Xdr + "col", Text(marker.Column)), new XElement(Xdr + "colOff", Text(marker.ColumnOffset)), new XElement(Xdr + "row", Text(marker.Row)), new XElement(Xdr + "rowOff", Text(marker.RowOffset)));
    }

    /// <summary>The transform of a picture, a shape, a connector, a 3D model or a group; null for a control and for the frame of a chart, which cannot be turned.</summary>
    XElement? Transform => Kept != null || Shape.Name.LocalName == "graphicFrame" && ObjectFrame.Model(Shape) == null ? null : ObjectFrame.Transform(Shape);

    /// <summary>Whether a turned object lies more across than along: Excel anchors the box it then stands in.</summary>
    static bool Across(double degrees) => ObjectFrame.Lies(degrees);

    void Move(long x, long y, long width, long height, double degrees)
    {
        var was = ModelElement != null || IsSmartArt ? Now : default;
        Lay(x, y, width, height, degrees);
        // A diagram is arranged anew for its new size; in a frame without room it stays as it was (measured).
        if (IsSmartArt && (was.Width, was.Height) != (width, height) && width > 0 && height > 0)
            Diagram?.Arrange(() => (Width, Height));
        Refit(was.Width, was.Height, width, height);
    }

    void Lay(long x, long y, long width, long height, double degrees)
    {
        if (Home.Canvas is { } canvas)
        {
            // In a chart the whole object stays within the edges.
            var lies = Across(degrees);
            var held = canvas.Held(lies ? (x + (width - height) / 2, y + (height - width) / 2, height, width) : (x, y, width, height));
            (x, y, width, height) = lies ? (held.X - (held.Height - held.Width) / 2, held.Y - (held.Width - held.Height) / 2, held.Height, held.Width) : held;
        }
        // The first corner stays on the sheet; of a turned object lying across that of the box it stands in.
        var aside = Across(degrees) ? (width - height) / 2 : 0;
        (x, y) = (Math.Max(0, x + aside) - aside, Math.Max(0, y - aside) + aside);
        if (parent != null)
        {
            var geometry = DrawingEdits.Geometry.Of(Sheet);
            Move(Frame(geometry) with { X = x, Y = y, Width = width, Height = height, Turn = degrees }, geometry);
            return;
        }
        if (Shape is { Name.LocalName: "grpSp" } group && Kept == null)
        {
            (ObjectFrame.Of(group) with { X = x, Y = y, Width = width, Height = height, Turn = degrees }).Write(group);
            Seat(Whole(new ObjectFrame(x, y, width, height, degrees).Box), Placement);
            Reseat(DrawingEdits.Geometry.Of(Sheet));
            return;
        }
        foreach (var transform in new[] { Transform, Transform != null && DrawingInk.Older(Shape) is { } older ? ObjectFrame.Transform(older) : null }.OfType<XElement>())
        {
            transform.SetAttributeValue("rot", degrees == 0 ? null : ((long)Math.Round(degrees * 60000)).ToString(CultureInfo.InvariantCulture));
            transform.Element(A + "off")?.ReplaceAttributes(new XAttribute("x", x), new XAttribute("y", y));
            transform.Element(A + "ext")?.ReplaceAttributes(new XAttribute("cx", width), new XAttribute("cy", height));
        }
        // What programs show that do not know the object lies where it does.
        foreach (var instead in Anchor.Elements().Where(e => e.Name.LocalName == "AlternateContent").Elements().Where(e => e.Name.LocalName == "Fallback").Elements().Where(e => e.Name == Xdr + "sp" || e.Name == Xdr + "pic").Elements(Xdr + "spPr").Elements(A + "xfrm"))
        {
            instead.Element(A + "off")?.ReplaceAttributes(new XAttribute("x", x), new XAttribute("y", y));
            instead.Element(A + "ext")?.ReplaceAttributes(new XAttribute("cx", width), new XAttribute("cy", height));
        }
        ObjectFrame.Settle(Shape);
        Seat(Across(degrees) ? (x + (width - height) / 2, y + (height - width) / 2, height, width) : (x, y, width, height), Placement);
    }

    /// <summary>Turns the object and puts its own box, the one it has before it is turned, at a place.</summary>
    internal void Turn(double left, double top, double degrees)
    {
        if (Transform == null)
            return;
        Change(() =>
        {
            var (_, _, width, height) = Now;
            Move(At(left), At(top), width, height, degrees);
        });
    }

    /// <summary>The object's own box, before it is turned: what Left, Top, Width and Height tell.</summary>
    (long X, long Y, long Width, long Height) Now => Frame(DrawingEdits.Geometry.Of(Sheet)) is var frame ? ((long)Math.Round(frame.X), (long)Math.Round(frame.Y), (long)Math.Round(frame.Width), (long)Math.Round(frame.Height)) : default;

    /// <summary>How far in places are counted from: 0 but for macros' shapes in charts.</summary>
    long Inset => Home.Canvas?.Inset ?? 0;

    /// <summary>A place in EMU from the corner of what the object stands on.</summary>
    long At(double points) => (long)Math.Round(points * Emu) + Inset;

    static long Whole(double points) => (long)Math.Round(points * Emu);

    /// <summary>How far left and up the object can lie: 0, but for macros' shapes in charts.</summary>
    internal double Edge => -Inset / Emu;

    /// <summary>How large the object is, in EMU.</summary>
    internal (long Width, long Height) Extent => Now is var now ? (now.Width, now.Height) : default;

    /// <summary>How far the object lies from the sheet's left edge, in points; one drawn in a chart from the chart's.</summary>
    public double Left { get => (Now.X - Inset) / Emu; set => Place(value, Top, Width, Height); }

    public double Top { get => (Now.Y - Inset) / Emu; set => Place(Left, value, Width, Height); }

    /// <summary>The object's own width, before it is turned. A turned object grows along itself: the edge it begins with stays where it is.</summary>
    public double Width { get => Now.Width / Emu; set => Grow(value, Height); }

    public double Height { get => Now.Height / Emu; set => Grow(Width, value); }

    /// <summary>
    /// Gives the object a size. Its middle goes half as far as it grows, along its own sides (measured: a shape of 100 by
    /// 40 points at 400, 20, turned by 30 degrees, made 160 wide stands at 395.98, 35).
    /// </summary>
    void Grow(double width, double height)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(width);
        ArgumentOutOfRangeException.ThrowIfNegative(height);
        Change(() =>
        {
            var (had, turned) = (Now, Rotation);
            var (wide, high) = (Whole(width), Whole(height));
            var (sin, cos) = Math.SinCos(turned * Math.PI / 180);
            var (along, down) = ((wide - had.Width) / 2.0, (high - had.Height) / 2.0);
            Move((long)Math.Round(had.X + along * (cos - 1) - down * sin), (long)Math.Round(had.Y + along * sin + down * (cos - 1)), wide, high, turned);
        });
    }

    /// <summary>Gives the object a place and a size in points. One drawn in a chart stays within its edges: it is moved, or made as small as the chart, where that needs it.</summary>
    public void Place(double left, double top, double width, double height)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(left, Edge);
        ArgumentOutOfRangeException.ThrowIfLessThan(top, Edge);
        ArgumentOutOfRangeException.ThrowIfNegative(width);
        ArgumentOutOfRangeException.ThrowIfNegative(height);
        Change(() => Move(At(left), At(top), Whole(width), Whole(height), Rotation));
    }

    /// <summary>Lays the object over cells, from the first one's corner to the last one's: F2:M17.</summary>
    public void Place(string range)
    {
        var geometry = DrawingEdits.Geometry.Of(Sheet);
        var (x, y, width, height) = Sheet.Area(RangeRef.Parse(range), geometry);
        var (left, top) = Corner(geometry);
        Change(() => Move(x - left, y - top, width, height, Rotation));
    }

    /// <summary>Where the corner lies on the sheet that the object's place is counted from: the chart's of one drawn in a chart.</summary>
    (long X, long Y) Corner(DrawingEdits.Geometry geometry) => Home.Canvas is { } canvas && canvas.Chart.Frame(geometry) is var frame ? ((long)Math.Round(frame.X), (long)Math.Round(frame.Y)) : default;

    /// <summary>The cells the object lies over.</summary>
    public RangeRef Cells
    {
        get
        {
            var geometry = DrawingEdits.Geometry.Of(Sheet);
            var box = parent != null ? Whole(Frame(geometry).Box) : Box(geometry);
            var (left, top) = Corner(geometry);
            var (from, to) = (geometry.Marker(left + box.X, top + box.Y), geometry.Marker(left + box.X + box.Width, top + box.Y + box.Height));
            return new RangeRef(from.Row, from.Column, Math.Max(from.Row, to.RowOffset == 0 ? to.Row - 1 : to.Row), Math.Max(from.Column, to.ColumnOffset == 0 ? to.Column - 1 : to.Column));
        }
    }

    /// <summary>How far the object is turned, clockwise in degrees: a member of a group with its group and on its own. A chart cannot be turned.</summary>
    public double Rotation
    {
        get => parent != null ? Frame(DrawingEdits.Geometry.Of(Sheet)).Turn : (SheetSections.Number(Transform, "rot") ?? 0) / 60000;
        set
        {
            Turnable();
            var turned = (value % 360 + 360) % 360;
            Change(() =>
            {
                var (x, y, width, height) = Now;
                Move(x, y, width, height, turned);
            });
        }
    }

    /// <summary>Charts and controls cannot be turned, nor can a group with one in it (measured).</summary>
    void Turnable()
    {
        if (Transform == null || Shape is { Name.LocalName: "grpSp" } group && group.Descendants().Any(e => e.Name.LocalName == "graphicFrame" && ObjectFrame.Model(e) == null || SheetObjects.StandsFor(e) > 0))
            throw new InvalidOperationException("This object cannot be turned.");
    }

    /// <summary>Whether the object is turned over, left to right and top to bottom: on its own, whatever its group is.</summary>
    public (bool Across, bool Down) Flipped => Transform != null && ObjectFrame.Of(Shape) is var own ? (own.Across, own.Down) : default;

    /// <summary>
    /// Turns the object over as a mirror shows it, left to right or top to bottom (Shape.Flip): one that is turned then is
    /// turned as far the other way.
    /// </summary>
    public void Flip(bool down = false)
    {
        Turnable();
        Change(() =>
        {
            var geometry = DrawingEdits.Geometry.Of(Sheet);
            var frame = Frame(geometry);
            frame = frame with { Turn = (360 - frame.Turn) % 360, Across = frame.Across != !down, Down = frame.Down != down };
            if (parent != null)
                Move(frame, geometry);
            else
                frame.Write(Shape, SpaceOf(Shape));
        });
    }

    /// <summary>Lays the object over all others, a member of a group over the others of it.</summary>
    public void BringToFront() => Change(() =>
    {
        if (parent != null)
        {
            var (one, last) = (Alternative(Shape), Alternative(Held(parent.Shape).Last()));
            if (one != last)
            {
                one.Remove();
                last.AddAfterSelf(one);
            }
            return;
        }
        if (Kept is { Drawn: null } kept)
        {
            kept.Raise(Home.Objects.All.Max(k => k.Level) + 1);
            return;
        }
        var moved = DrawingAnchors.Whole(Anchor);
        var root = moved.Parent!;
        moved.Remove();
        root.Add(moved);
    });

    /// <summary>Lays the object beneath all others, a member of a group beneath the others of it.</summary>
    public void SendToBack() => Change(() =>
    {
        if (parent != null)
        {
            var (one, first) = (Alternative(Shape), Alternative(Held(parent.Shape).First()));
            if (one != first)
            {
                one.Remove();
                first.AddBeforeSelf(one);
            }
            return;
        }
        if (Kept is { Drawn: null } kept)
        {
            kept.Raise(Home.Objects.All.Min(k => k.Level) - 1);
            return;
        }
        var moved = DrawingAnchors.Whole(Anchor);
        var root = moved.Parent!;
        moved.Remove();
        root.AddFirst(moved);
    });

    /// <summary>Takes the object off the sheet, with what belongs to it alone.</summary>
    public void Delete()
    {
        if (Slicer is { } slicer)
            slicer.Delete();
        else if (Timeline is { } timeline)
            timeline.Delete();
        else
            Drop();
    }

    void Drop()
    {
        Home.Drawable();
        // What a group holds may stand in other parts too.
        var group = Shape.Name.LocalName == "grpSp" ? Shape : null;
        var controls = group == null ? [] : ObjectCopies.Held(Sheet, group).Select(h => h.Kept).ToList();
        var filters = group == null ? [] : ObjectCopies.Filters(group).ToList();
        if (parent != null)
            Leave();
        else if (Kept is { } kept)
            Home.RemoveKept(kept);
        else
            Take();
        foreach (var control in controls)
            Home.RemoveKept(control);
        foreach (var (_, name, timeline) in filters)
        {
            if (timeline)
                Home.Timeline(name)?.Delete();
            else
                Home.Slicer(name)?.Delete();
        }
    }

    /// <summary>The chart of an object that is one; null for others.</summary>
    public Chart? Chart => Kind == DrawingKind.Chart && ChartPart != null ? new Chart(this) : null;

    /// <summary>The part of the chart the object is: of the kinds known for long, or of those Excel 2016 brought.</summary>
    internal string? ChartPart => ChartRelationship is { } link ? link.Target : null;

    Opc.Relationship? ChartRelationship =>
        (string?)Data()?.Elements().FirstOrDefault(e => e.Name.LocalName == "chart" && (e.Name.NamespaceName.EndsWith("/2006/chart", StringComparison.Ordinal) || e.Name.Namespace == Charts.ExtendedXml.Cx))?.Attribute(R + "id") is { } relation
        && Home.Workbook.Package.Relationship(part, relation) is { External: false } link && Home.Workbook.Package.Exists(link.Target) ? link : null;

    /// <summary>
    /// Puts another chart in the place of the one the object is, in a part and a frame of its own; the object keeps its place,
    /// its name and what else is said of it. The part of the chart before goes with those it alone names.
    /// </summary>
    /// <param name="make">Gives the frame for the drawing's part, the object's number and name and its place in EMU.</param>
    internal void Exchange(Func<string, int, string, (long X, long Y, long Width, long Height), XElement> make) => Change(() =>
    {
        var (had, old, held) = (ChartRelationship, Named, Shape);
        var own = ObjectFrame.Of(held);
        var frame = make(part, (int)(SheetSections.Number(old, "id") ?? 2), Name, parent != null ? Whole(own.Box) : Box(DrawingEdits.Geometry.Of(Sheet)));
        var said = frame.DescendantsAndSelf(Xdr + "cNvPr").First();
        said.ReplaceAttributes(old.Attributes());
        said.ReplaceNodes(old.Nodes());
        // In a group the frame itself says where it is.
        if (parent != null)
            own.Write(frame.DescendantsAndSelf(Xdr + "graphicFrame").First());
        Alternative(held).ReplaceWith(frame);
        if (had != null)
            SheetParts.Remove(Home.Workbook.Package, part, had);
    });

    /// <summary>The object's element for a drawing of another sheet, which names the chart's part by a relationship of its own.</summary>
    /// <param name="alone">Whether the drawing is that of a sheet the chart has for itself.</param>
    internal XElement Frame(string drawing, int number, string name, bool alone)
    {
        var link = ChartRelationship ?? throw new InvalidOperationException("The object is no chart.");
        var made = new XElement(Alternative(Shape));
        var (package, culture) = (Home.Workbook.Package, Home.Workbook.Culture);
        var id = SheetParts.Relate(package, drawing, link.Target, link.Type);
        var frame = made.DescendantsAndSelf(Xdr + "graphicFrame").First();
        if (parent != null)
            default(ObjectFrame).Write(frame);
        foreach (var chart in frame.Descendants().Where(e => e.Name.LocalName == "chart").Attributes(R + "id"))
            chart.Value = id;
        var said = frame.Descendants(Xdr + "cNvPr").First();
        said.SetAttributeValue("id", number.ToString(CultureInfo.InvariantCulture));
        said.SetAttributeValue("name", name);
        // On a sheet of its own the chart says that it is in no group.
        var newer = made.Name.LocalName == "AlternateContent";
        frame.Descendants(Xdr + "cNvGraphicFramePr").First().ReplaceNodes(alone ? new XElement(A + "graphicFrameLocks", newer ? null : new XAttribute("noGrp", "1")) : null);
        if (made.Elements().FirstOrDefault(e => e.Name.LocalName == "Fallback") is not { } fallback)
            return made;
        if (alone)
        {
            var part = SheetParts.Free(package, "/xl/charts/chart", ".xml");
            var (box, chart, note) = Charts.ExtendedMarkup.Alone(SheetParts.Add(package, drawing, part, [], Charts.ChartMarkup.PartType, Charts.ChartMarkup.PartContent), "rId1", culture);
            package.Replace(part, Encoding.UTF8.GetBytes(chart));
            SheetParts.Add(package, part, SheetParts.Free(package, "/xl/drawings/drawing", ".xml"), Encoding.UTF8.GetBytes(note), "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartUserShapes", "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml");
            fallback.ReplaceNodes(box);
        }
        else if (fallback.Element(Xdr + "graphicFrame") != null)
        {
            // Laid at its place it takes the size of the chart.
            fallback.ReplaceNodes(Charts.ExtendedMarkup.Note((0, 0, 0, 0), culture));
        }
        return made;
    }

    /// <summary>Takes the object off its sheet and leaves the chart's part to the other drawing that names it.</summary>
    internal void Release()
    {
        if (ChartRelationship is { } link)
            RangeEditor.Unrelate(Home.Workbook.Package, part, link.Id);
        if (parent != null)
            Leave();
        else
            Home.RemoveDrawing(part, Anchor);
    }

    /// <summary>Says which version of drawings a program has to know to show the object, by the prefix and the namespace files name it by.</summary>
    internal void Require((string Prefix, string Namespace) version) => Change(() =>
    {
        if (Shape.Parent is not { Name.LocalName: "Choice" } choice)
            return;
        choice.Attributes().Where(a => a.IsNamespaceDeclaration && a.Value.EndsWith("/chartex", StringComparison.Ordinal) || a.Name.LocalName == "Requires").Remove();
        choice.Add(new XAttribute(XNamespace.Xmlns + version.Prefix, version.Namespace), new XAttribute("Requires", version.Prefix));
    });

    /// <summary>The handwriting of an object as the file has it, in InkML; null for other objects.</summary>
    public byte[]? Ink => DrawingInk.PartOf(Home.Workbook, part, Shape) is { } ink ? Home.Workbook.Package.ReadBytes(ink) : null;

    /// <summary>The file of a picture as it was put in: PNG, JPEG, SVG and so on; of an embedded file, an ActiveX control and handwriting the picture that is kept of it. Null for other objects.</summary>
    public byte[]? Picture
    {
        get
        {
            var package = Home.Workbook.Package;
            string? source = part;
            var shape = Kept is { Kind: not KeptKind.Control } kept ? kept.Picture(out source) : DrawingInk.Older(Shape) ?? Shape;
            return source != null && shape?.Element(Xdr + "blipFill")?.Element(A + "blip")?.Attribute(R + "embed") is { } relation && package.Relationship(source, relation.Value) is { External: false } link && package.Exists(link.Target)
                ? package.ReadBytes(link.Target) : null;
        }
    }

    /// <summary>
    /// What is cut off a picture at its left, top, right and bottom, as parts of its width and height (0.1 for a tenth).
    /// What is left keeps its size: the object gets smaller by what is cut off.
    /// </summary>
    public (double Left, double Top, double Right, double Bottom) Crop
    {
        get
        {
            var cut = Shape.Element(Xdr + "blipFill")?.Element(A + "srcRect");
            double Side(string name) => (SheetSections.Number(cut, name) ?? 0) / 100000;
            return (Side("l"), Side("t"), Side("r"), Side("b"));
        }
        set
        {
            if (Shape.Element(Xdr + "blipFill") is not { } fill)
                throw new InvalidOperationException("Only a picture can be cropped.");
            if (value.Left + value.Right >= 1 || value.Top + value.Bottom >= 1)
                throw new ArgumentOutOfRangeException(nameof(value), "Nothing would be left of the picture.");
            Change(() =>
            {
                var (had, box) = (Crop, Now);
                var (whole, high) = (box.Width / (1 - had.Left - had.Right), box.Height / (1 - had.Top - had.Bottom));
                var cut = new XElement(A + "srcRect");
                foreach (var (name, side) in new[] { ("l", value.Left), ("t", value.Top), ("r", value.Right), ("b", value.Bottom) })
                {
                    if (side != 0)
                        cut.SetAttributeValue(name, ((long)Math.Round(side * 100000)).ToString(CultureInfo.InvariantCulture));
                }
                fill.Elements(A + "srcRect").Remove();
                if (cut.HasAttributes)
                    fill.Element(A + "blip")!.AddAfterSelf(cut);
                Move((long)Math.Round(box.X + (value.Left - had.Left) * whole), (long)Math.Round(box.Y + (value.Top - had.Top) * high),
                    (long)Math.Round(whole * (1 - value.Left - value.Right)), (long)Math.Round(high * (1 - value.Top - value.Bottom)), Rotation);
            });
        }
    }

    /// <summary>
    /// The text in a shape, its paragraphs apart by line breaks; null for an object that has none. That of a shape linked
    /// to a cell (<see cref="Formula"/>) is what the cell shows; set by hand it stays, with the link, until the cell shows
    /// something else.
    /// </summary>
    public string? Text
    {
        get => Control is { } control ? control.Text : LinkedTexts.Shown(Shape, Sheet).Element(Xdr + "txBody") is { } body
            ? string.Join("\n", body.Elements(A + "p").Select(p => string.Concat(p.Elements().Select(e => e.Name.LocalName == "br" ? "\n" : e.Element(A + "t")?.Value ?? "")))) : null;
        set
        {
            if (Control is { } control)
            {
                control.Text = value ?? "";
                return;
            }
            if (Kind != DrawingKind.Shape)
                throw new InvalidOperationException("Only a shape has a text.");
            Change(() => Drawings.DrawingMarkup.Write(Shape, value ?? ""));
        }
    }

    /// <summary>The cell the object begins in and how many points right of and below its corner; null for one that hangs on no cell.</summary>
    internal (int Row, int Column, double Left, double Top)? From => Corner("from");

    /// <summary>The cell the object ends in, null where the file gives its size instead.</summary>
    internal (int Row, int Column, double Left, double Top)? To => Corner("to");

    (int Row, int Column, double Left, double Top)? Corner(string name)
    {
        if (Kept?.Corners() is { } kept)
        {
            var at = name == "from" ? kept.From : kept.To;
            return (at.Row, at.Column, at.ColumnOffset / Emu, at.RowOffset / Emu);
        }
        if (Home.Canvas != null || Anchor.Element(Xdr + name) is not { } corner)
            return null;
        double Number(string part) => double.TryParse(corner.Element(Xdr + part)?.Value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var value) ? value : 0;
        return (Math.Clamp((int)Number("row"), 0, Grid.Rows - 1), Math.Clamp((int)Number("col"), 0, Grid.Columns - 1), Number("colOff") / Emu, Number("rowOff") / Emu);
    }

    /// <summary>The outline of a shape: prstGeom for one of the known kinds, custGeom for one of its own.</summary>
    internal XElement? Geometry => Shape.Element(Xdr + "spPr")?.Elements().FirstOrDefault(e => e.Name.LocalName is "prstGeom" or "custGeom");

    /// <summary>Where a shape's text stands: top, middle or bottom.</summary>
    internal string TextAnchor => (string?)Shape.Element(Xdr + "txBody")?.Element(A + "bodyPr")?.Attribute("anchor") switch { "ctr" => "middle", "b" => "bottom", _ => "top" };

    /// <summary>The paragraphs of a shape's text: each with its alignment and the font its first run is in.</summary>
    internal List<(string Text, string Align, Styles.CellFont Font)> Paragraphs()
    {
        var result = new List<(string, string, Styles.CellFont)>();
        if (LinkedTexts.Shown(Shape, Sheet).Element(Xdr + "txBody") is not { } body)
            return result;
        var styles = Home.Workbook.Styles;
        var usual = (Shape.Element(Xdr + "style")?.Element(A + "fontRef") is { } shared ? ShapeColors.Read(shared) : null) ?? Styles.StyleColor.FromTheme(1);
        foreach (var paragraph in body.Elements(A + "p"))
        {
            var text = string.Concat(paragraph.Elements().Select(e => e.Name.LocalName == "br" ? "\n" : e.Element(A + "t")?.Value ?? ""));
            var run = paragraph.Elements().FirstOrDefault(e => e.Name.LocalName is "r" or "fld")?.Element(A + "rPr");
            var typeface = (string?)run?.Element(A + "latin")?.Attribute("typeface");
            var font = new Styles.CellFont
            {
                Name = typeface is { Length: > 0 } && !typeface.StartsWith('+') ? typeface : styles.MinorFont ?? styles.DefaultFont.Name, Size = run != null && SheetSections.Number(run, "sz") is { } size ? size / 100 : 11,
                Bold = run != null && SheetSections.Flag(run, "b", false), Italic = run != null && SheetSections.Flag(run, "i", false),
                Color = run?.Element(A + "solidFill") is { } fill ? ShapeColors.Read(fill) ?? usual : usual,
            };
            result.Add((text, (string?)paragraph.Element(A + "pPr")?.Attribute("algn") switch { "ctr" => "center", "r" => "end", "just" => "justify", _ => "start" }, font));
        }
        return result;
    }

    /// <summary>Whether the object has a fill and a line of its own: a chart, and what another program draws in a frame, has none.</summary>
    internal bool HasLook => Shape.Element(Xdr + "spPr") != null;

    /// <summary>The object's fill and line.</summary>
    public ShapeLook Look
    {
        get
        {
            if (!HasLook)
                throw new InvalidOperationException("The look of a chart is that of its area.");
            return new ShapeLook(() => Shape, "spPr", Change, 12700, ["nvSpPr", "nvPicPr", "nvCxnSpPr", "blipFill", "spPr"]) { Home = () => (Home.Workbook, part) };
        }
    }

    public override string ToString() => $"{Kind} {Name} {Sheet.Name}!{Cells}";
}
