using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;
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
    /// <summary>SmartArt, a slicer or anything else a sheet can hold: it is kept, and can be moved.</summary>
    Other,
    /// <summary>A form control: a button, a check box, a list and so on (<see cref="SheetDrawing.Control"/>).</summary>
    Control,
    /// <summary>An ActiveX control, shown by the picture the file keeps of it.</summary>
    ActiveX,
    /// <summary>A file of another program, embedded or linked, shown by the picture that program made of it.</summary>
    Embedded,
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
/// quarters of one), counted from the sheet's first corner.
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
        Sheet = sheet;
        this.part = part;
        this.anchor = anchor;
        this.nth = nth;
        id = Id(anchor);
        if (SheetObjects.Stands(anchor) is > 0 and var shape && sheet.Objects.Find(shape) != null)
            stands = shape;
    }

    internal static string Id(XElement anchor) => (string?)Properties(anchor)?.Attribute("id") ?? "";

    static XElement? Object(XElement anchor) => anchor.Elements().FirstOrDefault(e => e.Name.LocalName is "sp" or "pic" or "graphicFrame" or "grpSp" or "cxnSp" or "contentPart")
        // An object newer versions know stands beside what older ones show for it.
        ?? anchor.Elements().FirstOrDefault(e => e.Name.LocalName == "AlternateContent")?.Elements().FirstOrDefault(e => e.Name.LocalName == "Choice")?.Elements().FirstOrDefault();

    static XElement? Properties(XElement anchor) => Object(anchor)?.Elements().FirstOrDefault()?.Elements().FirstOrDefault(e => e.Name.LocalName == "cNvPr");

    public Worksheet Sheet { get; }

    /// <summary>The object's element in the drawing as it is now: found again where the drawing was read anew.</summary>
    XElement Anchor
    {
        get
        {
            if (Kept is { } kept)
                return kept.Anchor;
            if (Sheet.DrawingPart is not { } at || at != part)
                throw new InvalidOperationException("The object was deleted.");
            var root = Sheet.Workbook.Parts.Read(part).Root!;
            if (DrawingAnchors.Whole(anchor).Parent != root)
                anchor = DrawingAnchors.Of(root).Where(e => Id(e) == id).ElementAtOrDefault(nth) ?? throw new InvalidOperationException("The object was deleted.");
            return anchor;
        }
    }

    /// <summary>Where the object stands among those of its sheet (Worksheet.Drawings).</summary>
    internal int Index => Sheet.IndexOf(Anchor, stands);

    XElement Shape => Object(Anchor) ?? throw new InvalidOperationException("The object was deleted.");

    XElement Named => Properties(Anchor) ?? throw new InvalidOperationException("The object was deleted.");

    /// <summary>Changes the object's element in the drawing itself.</summary>
    internal void Edit(Action<XElement> change) => Change(() => change(Shape));

    void Change(Action change)
    {
        Sheet.Drawable();
        if (Kept is { } kept)
        {
            change();
            if (kept is { ControlKind: ControlKind.CheckBox or ControlKind.OptionButton, Shape: { } shape } && LegacyColors.Write(kept.Anchor, shape, Sheet.Workbook))
                kept.Changed("legacy");
            kept.Changed("drawing");
            kept.Write();
            return;
        }
        change();
        Sheet.Workbook.Parts.Write(part, Sheet.Workbook.Parts.Read(part));
    }

    public DrawingKind Kind => Kept?.Kind switch { KeptKind.Control => DrawingKind.Control, KeptKind.ActiveX => DrawingKind.ActiveX, KeptKind.Embedded => DrawingKind.Embedded, _ => ShapeKind };

    DrawingKind ShapeKind => Shape.Name.LocalName switch
    {
        "pic" => DrawingKind.Picture,
        "sp" => DrawingKind.Shape,
        "cxnSp" => DrawingKind.Connector,
        "grpSp" => DrawingKind.Group,
        "graphicFrame" when Data()?.Attribute("uri")?.Value.Contains("/chart", StringComparison.Ordinal) == true => DrawingKind.Chart,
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
            Change(() =>
            {
                Named.SetAttributeValue("name", value);
                Kept?.Rename(value);
            });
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
                Named.SetAttributeValue("descr", said);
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
                SheetSections.Flag(Named, "hidden", value, false);
        });
    }

    XElement Client => Anchor.Element(Xdr + "clientData") ?? throw new InvalidOperationException("The object was deleted.");

    /// <summary>Whether the object is printed with its sheet.</summary>
    public bool Prints
    {
        get => Kept?.Prints ?? SheetSections.Flag(Client, "fPrintsWithSheet", true);
        set => Change(() =>
        {
            Kept?.Set("print", value ? null : "0", "PrintObject", value ? null : "False");
            SheetSections.Flag(Client, "fPrintsWithSheet", value, true);
        });
    }

    /// <summary>Whether the object cannot be changed while the sheet and its objects are protected.</summary>
    public bool Locked
    {
        get => Kept?.Locked ?? SheetSections.Flag(Client, "fLocksWithSheet", true);
        set => Change(() =>
        {
            Kept?.Set("locked", value ? null : "0", "Locked", value ? null : "False");
            SheetSections.Flag(Client, "fLocksWithSheet", value, true);
        });
    }

    public DrawingPlacement Placement
    {
        get => Kept?.Corners() is { } kept ? kept.Placement : Anchor.Name.LocalName switch
        {
            "oneCellAnchor" => DrawingPlacement.Move,
            "absoluteAnchor" => DrawingPlacement.Fixed,
            _ => (string?)Anchor.Attribute("editAs") switch { "oneCell" => DrawingPlacement.Move, "absolute" => DrawingPlacement.Fixed, _ => DrawingPlacement.MoveAndSize },
        };
        set => Change(() => Seat(Box(new DrawingEdits.Geometry(Sheet)), value));
    }

    /// <summary>The object's place on the sheet in EMU: that of the box around it as it lies there turned.</summary>
    (long X, long Y, long Width, long Height) Box(DrawingEdits.Geometry geometry)
    {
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
        var geometry = new DrawingEdits.Geometry(Sheet);
        var (from, to) = (geometry.Marker(Math.Max(0, box.X), Math.Max(0, box.Y)), geometry.Marker(Math.Max(0, box.X) + box.Width, Math.Max(0, box.Y) + box.Height));
        if (Kept is { } kept)
        {
            if (kept.ControlKind is { } kind && placement == Placement)
            {
                box = ControlSizes.Sized(kind, box);
                to = geometry.Marker(Math.Max(0, box.X) + box.Width, Math.Max(0, box.Y) + box.Height);
            }
            kept.Seat(new Corner(from), new Corner(to), placement, geometry);
            return;
        }
        // What older versions of Excel show in the object's place goes with it.
        foreach (var other in DrawingAnchors.Others(Anchor))
            Seat(other, from, to, placement);
        anchor = Seat(Anchor, from, to, placement);
    }

    static XElement Seat(XElement old, (int, long, int, long) from, (int, long, int, long) to, DrawingPlacement placement)
    {
        var made = new XElement(Xdr + "twoCellAnchor", placement switch { DrawingPlacement.Move => new XAttribute("editAs", "oneCell"), DrawingPlacement.Fixed => new XAttribute("editAs", "absolute"), _ => null },
            Corner("from", from), Corner("to", to), old.Elements().Where(e => e.Name.LocalName is not ("from" or "to" or "pos" or "ext")));
        old.ReplaceWith(made);
        return made;
    }

    internal static XElement Corner(string name, (int Column, long ColumnOffset, int Row, long RowOffset) marker)
    {
        static string Text(long value) => value.ToString(CultureInfo.InvariantCulture);
        return new XElement(Xdr + name, new XElement(Xdr + "col", Text(marker.Column)), new XElement(Xdr + "colOff", Text(marker.ColumnOffset)), new XElement(Xdr + "row", Text(marker.Row)), new XElement(Xdr + "rowOff", Text(marker.RowOffset)));
    }

    /// <summary>The transform of a picture, shape or connector; null for a frame or a group, which cannot be turned here.</summary>
    XElement? Transform => Kept != null ? null : Shape.Element(Xdr + "spPr")?.Element(A + "xfrm");

    /// <summary>Whether a turned object lies more across than along: Excel anchors the box it then stands in.</summary>
    static bool Across(double degrees) => ((degrees % 180 + 180) % 180) is >= 45 and < 135;

    /// <summary>The object's own box, before it is turned: what Left, Top, Width and Height tell.</summary>
    (long X, long Y, long Width, long Height) Upright(DrawingEdits.Geometry geometry)
    {
        var box = Box(geometry);
        return Across(Rotation) ? (box.X + (box.Width - box.Height) / 2, box.Y + (box.Height - box.Width) / 2, box.Height, box.Width) : box;
    }

    void Move(long x, long y, long width, long height, double degrees)
    {
        // The first corner stays on the sheet; of a turned object lying across that of the box it stands in.
        var aside = Across(degrees) ? (width - height) / 2 : 0;
        (x, y) = (Math.Max(0, x + aside) - aside, Math.Max(0, y - aside) + aside);
        if (Transform is { } transform)
        {
            transform.SetAttributeValue("rot", degrees == 0 ? null : ((long)Math.Round(degrees * 60000)).ToString(CultureInfo.InvariantCulture));
            transform.Element(A + "off")?.ReplaceAttributes(new XAttribute("x", x), new XAttribute("y", y));
            transform.Element(A + "ext")?.ReplaceAttributes(new XAttribute("cx", width), new XAttribute("cy", height));
        }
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
            Move((long)Math.Round(left * Emu), (long)Math.Round(top * Emu), width, height, degrees);
        });
    }

    (long X, long Y, long Width, long Height) Now => Upright(new DrawingEdits.Geometry(Sheet));

    /// <summary>How far the object lies from the sheet's left edge, in points.</summary>
    public double Left { get => Now.X / Emu; set => Place(value, Top, Width, Height); }

    public double Top { get => Now.Y / Emu; set => Place(Left, value, Width, Height); }

    public double Width { get => Now.Width / Emu; set => Place(Left, Top, value, Height); }

    public double Height { get => Now.Height / Emu; set => Place(Left, Top, Width, value); }

    /// <summary>Gives the object a place and a size in points.</summary>
    public void Place(double left, double top, double width, double height)
    {
        foreach (var value in new[] { left, top, width, height })
            ArgumentOutOfRangeException.ThrowIfNegative(value);
        Change(() => Move((long)Math.Round(left * Emu), (long)Math.Round(top * Emu), (long)Math.Round(width * Emu), (long)Math.Round(height * Emu), Rotation));
    }

    /// <summary>Lays the object over cells, from the first one's corner to the last one's: F2:M17.</summary>
    public void Place(string range)
    {
        var geometry = new DrawingEdits.Geometry(Sheet);
        var (x, y, width, height) = Sheet.Area(RangeRef.Parse(range), geometry);
        Change(() => Move(x, y, width, height, Rotation));
    }

    /// <summary>The cells the object lies over.</summary>
    public RangeRef Cells
    {
        get
        {
            var geometry = new DrawingEdits.Geometry(Sheet);
            var box = Box(geometry);
            var (from, to) = (geometry.Marker(box.X, box.Y), geometry.Marker(box.X + box.Width, box.Y + box.Height));
            return new RangeRef(from.Row, from.Column, Math.Max(from.Row, to.RowOffset == 0 ? to.Row - 1 : to.Row), Math.Max(from.Column, to.ColumnOffset == 0 ? to.Column - 1 : to.Column));
        }
    }

    /// <summary>How far the object is turned, clockwise in degrees. A chart cannot be turned.</summary>
    public double Rotation
    {
        get => (SheetSections.Number(Transform, "rot") ?? 0) / 60000;
        set
        {
            if (Transform == null)
                throw new InvalidOperationException("This object cannot be turned.");
            var turned = (value % 360 + 360) % 360;
            Change(() =>
            {
                var (x, y, width, height) = Now;
                Move(x, y, width, height, turned);
            });
        }
    }

    /// <summary>Lays the object over all others.</summary>
    public void BringToFront() => Change(() =>
    {
        if (Kept is { Drawn: null } kept)
        {
            kept.Raise(Sheet.Objects.All.Max(k => k.Level) + 1);
            return;
        }
        var moved = DrawingAnchors.Whole(Anchor);
        var root = moved.Parent!;
        moved.Remove();
        root.Add(moved);
    });

    /// <summary>Lays the object beneath all others.</summary>
    public void SendToBack() => Change(() =>
    {
        if (Kept is { Drawn: null } kept)
        {
            kept.Raise(Sheet.Objects.All.Min(k => k.Level) - 1);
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
        Sheet.Drawable();
        if (Kept is { } kept)
            Sheet.RemoveKept(kept);
        else
            Sheet.RemoveDrawing(part, Anchor);
    }

    /// <summary>The chart of an object that is one; null for others, and for the kinds of charts Excel 2016 brought.</summary>
    public Chart? Chart
    {
        get
        {
            if ((string?)Data()?.Elements().FirstOrDefault(e => e.Name.LocalName == "chart" && e.Name.NamespaceName.EndsWith("/2006/chart", StringComparison.Ordinal))?.Attribute(R + "id") is not { } relation
                || Sheet.Workbook.Package.Relationship(part, relation) is not { External: false } link || !Sheet.Workbook.Package.Exists(link.Target))
                return null;
            return new Chart(this, link.Target);
        }
    }

    /// <summary>The file of a picture as it was put in: PNG, JPEG, SVG and so on. Null for other objects.</summary>
    public byte[]? Picture
    {
        get
        {
            var package = Sheet.Workbook.Package;
            return Shape.Element(Xdr + "blipFill")?.Element(A + "blip")?.Attribute(R + "embed") is { } relation && package.Relationship(part, relation.Value) is { External: false } link && package.Exists(link.Target)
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

    /// <summary>The text in a shape, its paragraphs apart by line breaks; null for an object that has none.</summary>
    public string? Text
    {
        get => Control is { } control ? control.Text : Shape.Element(Xdr + "txBody") is { } body ? string.Join("\n", body.Elements(A + "p").Select(p => string.Concat(p.Elements().Select(e => e.Name.LocalName == "br" ? "\n" : e.Element(A + "t")?.Value ?? "")))) : null;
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
        if (Anchor.Element(Xdr + name) is not { } corner)
            return null;
        double Number(string part) => double.TryParse(corner.Element(Xdr + part)?.Value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out var value) ? value : 0;
        return (Math.Clamp((int)Number("row"), 0, Grid.Rows - 1), Math.Clamp((int)Number("col"), 0, Grid.Columns - 1), Number("colOff") / Emu, Number("rowOff") / Emu);
    }

    /// <summary>Whether the object is turned over, left to right and top to bottom.</summary>
    internal (bool Across, bool Down) Flipped => Shape.Element(Xdr + "spPr")?.Element(A + "xfrm") is { } frame ? (SheetSections.Flag(frame, "flipH", false), SheetSections.Flag(frame, "flipV", false)) : default;

    /// <summary>The outline of a shape: prstGeom for one of the known kinds, custGeom for one of its own.</summary>
    internal XElement? Geometry => Shape.Element(Xdr + "spPr")?.Elements().FirstOrDefault(e => e.Name.LocalName is "prstGeom" or "custGeom");

    /// <summary>Where a shape's text stands: top, middle or bottom.</summary>
    internal string TextAnchor => (string?)Shape.Element(Xdr + "txBody")?.Element(A + "bodyPr")?.Attribute("anchor") switch { "ctr" => "middle", "b" => "bottom", _ => "top" };

    /// <summary>The paragraphs of a shape's text: each with its alignment and the font its first run is in.</summary>
    internal List<(string Text, string Align, Styles.CellFont Font)> Paragraphs()
    {
        var result = new List<(string, string, Styles.CellFont)>();
        if (Shape.Element(Xdr + "txBody") is not { } body)
            return result;
        var styles = Sheet.Workbook.Styles;
        var usual = (Shape.Element(Xdr + "style")?.Element(A + "fontRef") is { } shared ? ShapeColors.Read(shared) : null) ?? Styles.StyleColor.FromTheme(1);
        foreach (var paragraph in body.Elements(A + "p"))
        {
            var text = string.Concat(paragraph.Elements().Select(e => e.Name.LocalName == "br" ? "\n" : e.Element(A + "t")?.Value ?? ""));
            var run = paragraph.Elements(A + "r").FirstOrDefault()?.Element(A + "rPr");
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

    /// <summary>The object's fill and line.</summary>
    public ShapeLook Look
    {
        get
        {
            if (Shape.Element(Xdr + "spPr") == null)
                throw new InvalidOperationException("The look of a chart is that of its area.");
            return new ShapeLook(() => Shape, "spPr", Change, 12700, ["nvSpPr", "nvPicPr", "nvCxnSpPr", "blipFill", "spPr"]);
        }
    }

    public override string ToString() => $"{Kind} {Name} {Sheet.Name}!{Cells}";
}
