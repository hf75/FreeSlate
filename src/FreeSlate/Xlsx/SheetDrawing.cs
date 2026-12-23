using System.Globalization;
using System.Text;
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
    /// <summary>SmartArt, an ink stroke or anything else a sheet can hold: it is kept, and can be moved.</summary>
    Other,
    /// <summary>A slicer (<see cref="SheetDrawing.Slicer"/>).</summary>
    Slicer,
    /// <summary>A timeline (<see cref="SheetDrawing.Timeline"/>).</summary>
    Timeline,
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

    /// <summary>Changes the object's element in the drawing itself.</summary>
    internal void Edit(Action<XElement> change) => Change(() => change(Shape));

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
        "graphicFrame" when SlicerName != null => DrawingKind.Slicer,
        "graphicFrame" when TimelineName != null => DrawingKind.Timeline,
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

    XElement Client => Said ?? throw new InvalidOperationException("The object was deleted.");

    /// <summary>What the file says of printing and locking; a damaged one may leave it out, the usual holds then.</summary>
    XElement? Said => Anchor.Element(Xdr + "clientData");

    /// <summary>Whether the object is printed with its sheet.</summary>
    public bool Prints
    {
        get => Said is not { } said || SheetSections.Flag(said, "fPrintsWithSheet", true);
        set => Change(() => SheetSections.Flag(Client, "fPrintsWithSheet", value, true));
    }

    /// <summary>Whether the object cannot be changed while the sheet and its objects are protected.</summary>
    public bool Locked
    {
        get => Said is not { } said || SheetSections.Flag(said, "fLocksWithSheet", true);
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
        Refit(made, box);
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
        // The first corner stays on the sheet; of a turned object lying across that of the box it stands in.
        var aside = Across(degrees) ? (width - height) / 2 : 0;
        (x, y) = (Math.Max(0, x + aside) - aside, Math.Max(0, y - aside) + aside);
        if (Transform is { } transform)
        {
            transform.SetAttributeValue("rot", degrees == 0 ? null : ((long)Math.Round(degrees * 60000)).ToString(CultureInfo.InvariantCulture));
            transform.Element(A + "off")?.ReplaceAttributes(new XAttribute("x", x), new XAttribute("y", y));
            transform.Element(A + "ext")?.ReplaceAttributes(new XAttribute("cx", width), new XAttribute("cy", height));
        }
        // What programs show that do not know the object lies where it does.
        foreach (var instead in Anchor.Elements().Where(e => e.Name.LocalName == "AlternateContent").Elements().Where(e => e.Name.LocalName == "Fallback").Elements(Xdr + "sp").Elements(Xdr + "spPr").Elements(A + "xfrm"))
        {
            instead.Element(A + "off")?.ReplaceAttributes(new XAttribute("x", x), new XAttribute("y", y));
            instead.Element(A + "ext")?.ReplaceAttributes(new XAttribute("cx", width), new XAttribute("cy", height));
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
        if (Slicer is { } slicer)
            slicer.Delete();
        else if (Timeline is { } timeline)
            timeline.Delete();
        else
        {
            Sheet.Drawable();
            Take();
        }
    }

    /// <summary>The chart of an object that is one; null for others.</summary>
    public Chart? Chart => Kind == DrawingKind.Chart && ChartPart != null ? new Chart(this) : null;

    /// <summary>The part of the chart the object is: of the kinds known for long, or of those Excel 2016 brought.</summary>
    internal string? ChartPart => ChartRelationship is { } link ? link.Target : null;

    Opc.Relationship? ChartRelationship =>
        (string?)Data()?.Elements().FirstOrDefault(e => e.Name.LocalName == "chart" && (e.Name.NamespaceName.EndsWith("/2006/chart", StringComparison.Ordinal) || e.Name.Namespace == Charts.ExtendedXml.Cx))?.Attribute(R + "id") is { } relation
        && Sheet.Workbook.Package.Relationship(part, relation) is { External: false } link && Sheet.Workbook.Package.Exists(link.Target) ? link : null;

    /// <summary>
    /// Puts another chart in the place of the one the object is, in a part and a frame of its own; the object keeps its place,
    /// its name and what else is said of it. The part of the chart before goes with those it alone names.
    /// </summary>
    /// <param name="make">Gives the frame for the drawing's part, the object's number and name and its place in EMU.</param>
    internal void Exchange(Func<string, int, string, (long X, long Y, long Width, long Height), XElement> make) => Change(() =>
    {
        var (had, old) = (ChartRelationship, Named);
        var frame = make(part, (int)(SheetSections.Number(old, "id") ?? 2), Name, Box(new DrawingEdits.Geometry(Sheet)));
        var said = frame.DescendantsAndSelf(Xdr + "cNvPr").First();
        said.ReplaceAttributes(old.Attributes());
        said.ReplaceNodes(old.Nodes());
        var held = Object(Anchor)!;
        (held.Ancestors().FirstOrDefault(e => e.Name.LocalName == "AlternateContent" && e.Parent == Anchor) ?? held).ReplaceWith(frame);
        if (had != null)
            SheetParts.Remove(Sheet.Workbook.Package, part, had);
    });

    /// <summary>The object's element for a drawing of another sheet, which names the chart's part by a relationship of its own.</summary>
    /// <param name="alone">Whether the drawing is that of a sheet the chart has for itself.</param>
    internal XElement Frame(string drawing, int number, string name, bool alone)
    {
        var link = ChartRelationship ?? throw new InvalidOperationException("The object is no chart.");
        var held = Shape;
        var made = new XElement(held.Ancestors().FirstOrDefault(e => e.Name.LocalName == "AlternateContent" && e.Parent == Anchor) ?? held);
        var (package, culture) = (Sheet.Workbook.Package, Sheet.Workbook.Culture);
        var id = SheetParts.Relate(package, drawing, link.Target, link.Type);
        var frame = made.DescendantsAndSelf(Xdr + "graphicFrame").First();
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
            RangeEditor.Unrelate(Sheet.Workbook.Package, part, link.Id);
        Sheet.RemoveDrawing(part, Anchor);
    }

    /// <summary>Says which version of drawings a program has to know to show the object, by the prefix and the namespace files name it by.</summary>
    internal void Require((string Prefix, string Namespace) version) => Change(() =>
    {
        if (Anchor.Elements().Where(e => e.Name.LocalName == "AlternateContent").Elements().FirstOrDefault(e => e.Name.LocalName == "Choice") is not { } choice)
            return;
        choice.Attributes().Where(a => a.IsNamespaceDeclaration && a.Value.EndsWith("/chartex", StringComparison.Ordinal) || a.Name.LocalName == "Requires").Remove();
        choice.Add(new XAttribute(XNamespace.Xmlns + version.Prefix, version.Namespace), new XAttribute("Requires", version.Prefix));
    });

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

    /// <summary>The cell the object begins in and how many points right of and below its corner; null for one that hangs on no cell.</summary>
    internal (int Row, int Column, double Left, double Top)? From => Corner("from");

    /// <summary>The cell the object ends in, null where the file gives its size instead.</summary>
    internal (int Row, int Column, double Left, double Top)? To => Corner("to");

    (int Row, int Column, double Left, double Top)? Corner(string name)
    {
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
