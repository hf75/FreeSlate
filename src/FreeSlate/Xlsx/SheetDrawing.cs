using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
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
    /// <summary>SmartArt, a slicer, an ink stroke or anything else a sheet can hold: it is kept, and can be moved.</summary>
    Other,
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
public sealed class SheetDrawing
{
    static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const double Emu = 12700;

    readonly string part;
    readonly string id;
    readonly int nth;
    XElement anchor;

    internal SheetDrawing(Worksheet sheet, string part, XElement anchor)
    {
        Sheet = sheet;
        this.part = part;
        this.anchor = anchor;
        id = Id(anchor);
        nth = anchor.ElementsBeforeSelf().Count(e => Id(e) == id);
    }

    static string Id(XElement anchor) => (string?)Properties(anchor)?.Attribute("id") ?? "";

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
            if (Sheet.DrawingPart is not { } at || at != part)
                throw new InvalidOperationException("The object was deleted.");
            var root = Sheet.Workbook.Parts.Read(part).Root!;
            if (anchor.Parent != root)
                anchor = root.Elements().Where(e => Id(e) == id).ElementAtOrDefault(nth) ?? throw new InvalidOperationException("The object was deleted.");
            return anchor;
        }
    }

    /// <summary>Where the object stands among those of its sheet (Worksheet.Drawings).</summary>
    internal int Index => Anchor.ElementsBeforeSelf().Count(e => e.Name.LocalName is "twoCellAnchor" or "oneCellAnchor" or "absoluteAnchor");

    XElement Shape => Object(Anchor) ?? throw new InvalidOperationException("The object was deleted.");

    XElement Named => Properties(Anchor) ?? throw new InvalidOperationException("The object was deleted.");

    void Change(Action change)
    {
        Sheet.Drawable();
        change();
        Sheet.Workbook.Parts.Write(part, Sheet.Workbook.Parts.Read(part));
    }

    public DrawingKind Kind => Shape.Name.LocalName switch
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
            Change(() => Named.SetAttributeValue("name", value));
        }
    }

    /// <summary>What a screen reader says in the object's place; empty for nothing.</summary>
    public string Description
    {
        get => (string?)Named.Attribute("descr") ?? "";
        set => Change(() => Named.SetAttributeValue("descr", string.IsNullOrEmpty(value) ? null : value));
    }

    public bool Hidden
    {
        get => SheetSections.Flag(Named, "hidden", false);
        set => Change(() => SheetSections.Flag(Named, "hidden", value, false));
    }

    XElement Client => Anchor.Element(Xdr + "clientData") ?? throw new InvalidOperationException("The object was deleted.");

    /// <summary>Whether the object is printed with its sheet.</summary>
    public bool Prints
    {
        get => SheetSections.Flag(Client, "fPrintsWithSheet", true);
        set => Change(() => SheetSections.Flag(Client, "fPrintsWithSheet", value, true));
    }

    /// <summary>Whether the object cannot be changed while the sheet and its objects are protected.</summary>
    public bool Locked
    {
        get => SheetSections.Flag(Client, "fLocksWithSheet", true);
        set => Change(() => SheetSections.Flag(Client, "fLocksWithSheet", value, true));
    }

    public DrawingPlacement Placement
    {
        get => Anchor.Name.LocalName switch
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
        var from = DrawingEdits.Marker(Anchor, "from");
        var to = DrawingEdits.Marker(Anchor, "to");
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
        var old = Anchor;
        var made = new XElement(Xdr + "twoCellAnchor", placement switch { DrawingPlacement.Move => new XAttribute("editAs", "oneCell"), DrawingPlacement.Fixed => new XAttribute("editAs", "absolute"), _ => null },
            Corner("from", geometry.Marker(Math.Max(0, box.X), Math.Max(0, box.Y))), Corner("to", geometry.Marker(Math.Max(0, box.X) + box.Width, Math.Max(0, box.Y) + box.Height)),
            old.Elements().Where(e => e.Name.LocalName is not ("from" or "to" or "pos" or "ext")));
        old.ReplaceWith(made);
        anchor = made;
    }

    internal static XElement Corner(string name, (int Column, long ColumnOffset, int Row, long RowOffset) marker)
    {
        static string Text(long value) => value.ToString(CultureInfo.InvariantCulture);
        return new XElement(Xdr + name, new XElement(Xdr + "col", Text(marker.Column)), new XElement(Xdr + "colOff", Text(marker.ColumnOffset)), new XElement(Xdr + "row", Text(marker.Row)), new XElement(Xdr + "rowOff", Text(marker.RowOffset)));
    }

    /// <summary>The transform of a picture, shape or connector; null for a frame or a group, which cannot be turned here.</summary>
    XElement? Transform => Shape.Element(Xdr + "spPr")?.Element(A + "xfrm");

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
        // The first corner stays on the sheet.
        (x, y) = (Math.Max(0, x), Math.Max(0, y));
        if (Transform is { } transform)
        {
            transform.SetAttributeValue("rot", degrees == 0 ? null : ((long)Math.Round(degrees * 60000)).ToString(CultureInfo.InvariantCulture));
            transform.Element(A + "off")?.ReplaceAttributes(new XAttribute("x", x), new XAttribute("y", y));
            transform.Element(A + "ext")?.ReplaceAttributes(new XAttribute("cx", width), new XAttribute("cy", height));
        }
        Seat(Across(degrees) ? (x + (width - height) / 2, y + (height - width) / 2, height, width) : (x, y, width, height), Placement);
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
        var (moved, root) = (Anchor, Anchor.Parent!);
        moved.Remove();
        root.Add(moved);
    });

    /// <summary>Lays the object beneath all others.</summary>
    public void SendToBack() => Change(() =>
    {
        var (moved, root) = (Anchor, Anchor.Parent!);
        moved.Remove();
        root.AddFirst(moved);
    });

    /// <summary>Takes the object off the sheet, with what belongs to it alone.</summary>
    public void Delete()
    {
        Sheet.Drawable();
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
        get => Shape.Element(Xdr + "txBody") is { } body ? string.Join("\n", body.Elements(A + "p").Select(p => string.Concat(p.Elements().Select(e => e.Name.LocalName == "br" ? "\n" : e.Element(A + "t")?.Value ?? "")))) : null;
        set
        {
            if (Kind != DrawingKind.Shape)
                throw new InvalidOperationException("Only a shape has a text.");
            Change(() => Drawings.DrawingMarkup.Write(Shape, value ?? ""));
        }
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
