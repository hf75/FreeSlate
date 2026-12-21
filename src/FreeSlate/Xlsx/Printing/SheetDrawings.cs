using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Opc;
using FreeSlate.Pptx;
using FreeSlate.Rendering;

namespace FreeSlate.Xlsx.Printing;

/// <summary>
/// A sheet's drawing (ECMA-376 Part 1, 20.5): its pictures, shapes, text boxes, groups, connectors and charts, drawn by
/// the slide renderer as the PresentationML shapes they are written like, each where its anchor puts it on the page.
/// An object that does not print with the sheet (fPrintsWithSheet) and a hidden one are left out, as Excel leaves them
/// out of what prints (tests/corpus/xlsx/print/d-extent).
/// </summary>
sealed class SheetDrawings
{
    static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

    /// <summary>English Metric Units in a pixel at 96 to the inch, and in a point.</summary>
    const double EmuPerPixel = 9525, EmuPerPoint = 12700;

    /// <summary>
    /// An anchored object: the cell its first corner lies in with the offset into it (EMU), and the cell its last corner
    /// lies in with the offset into that. A sized object (one anchored by one cell or by its position) keeps its size,
    /// Width by Height in EMU, wherever its cells print; its last cell is where that size ends on the screen.
    /// </summary>
    public sealed record Anchor(int Column, long ColumnOffset, int Row, long RowOffset, int ToColumn, long ToColumnOffset, int ToRow, long ToRowOffset,
        bool Sized, long Width, long Height, XElement Shape);

    readonly Workbook book;
    readonly Worksheet sheet;
    readonly string part;
    (SvgPaint Paint, SlideRenderer Renderer)? renderer;
    PresentationContext? presentation;

    /// <summary>The chart parts given the values of their cells for the renderer's context (see ChartValues).</summary>
    readonly HashSet<string> live = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>What keeps the pictures the drawn objects name (see Rendering.Pictures), for the scenes that show them.</summary>
    public object? Pictures => presentation != null ? Rendering.Pictures.Taken(presentation) : null;

    /// <summary>The anchored objects in the order they are drawn, the later over the earlier.</summary>
    public List<Anchor> Anchors { get; } = [];

    SheetDrawings(Worksheet sheet, string part)
    {
        book = sheet.Workbook;
        this.sheet = sheet;
        this.part = part;
    }

    /// <summary>A sheet's drawing, or null for a sheet without one or without an object that prints.</summary>
    public static SheetDrawings? Read(SheetPrint print)
    {
        var sheet = print.Sheet;
        var package = sheet.Workbook.Package;
        if (sheet.Part is not { } sheetPart || package.FirstRelationship(sheetPart, "drawing") is not { External: false } relationship
            || !package.Exists(relationship.Target))
            return null;
        XDocument document;
        try
        {
            document = package.ReadXml(relationship.Target);
        }
        catch (System.Xml.XmlException)
        {
            return null;
        }
        MarkupCompatibility.Process(document, chartEx: true);
        var drawings = new SheetDrawings(sheet, relationship.Target);
        foreach (var anchor in document.Root?.Elements() ?? [])
        {
            var shape = anchor.Elements().FirstOrDefault(e => e.Name.LocalName is "sp" or "pic" or "graphicFrame" or "grpSp" or "cxnSp");
            if (shape == null || anchor.Element(Xdr + "clientData")?.Attribute("fPrintsWithSheet")?.Value is "0" or "false"
                || shape.Descendants().FirstOrDefault(e => e.Name.LocalName == "cNvPr")?.Attribute("hidden")?.Value is "1" or "true")
                continue;
            var from = anchor.Element(Xdr + "from");
            var to = anchor.Element(Xdr + "to");
            var ext = anchor.Element(Xdr + "ext");
            switch (anchor.Name.LocalName)
            {
                case "twoCellAnchor" when from != null && to != null:
                    drawings.Anchors.Add(new Anchor(Number(from, "col", Grid.Columns), Offset(from, "colOff"), Number(from, "row", Grid.Rows), Offset(from, "rowOff"),
                        Number(to, "col", Grid.Columns), Offset(to, "colOff"), Number(to, "row", Grid.Rows), Offset(to, "rowOff"), false, 0, 0, shape));
                    break;
                case "oneCellAnchor" when from != null && ext != null:
                    drawings.Anchors.Add(Sized(print, Number(from, "col", Grid.Columns), Offset(from, "colOff"), Number(from, "row", Grid.Rows), Offset(from, "rowOff"),
                        Long(ext, "cx"), Long(ext, "cy"), shape));
                    break;
                case "absoluteAnchor" when anchor.Element(Xdr + "pos") is { } pos && ext != null && !sheet.HasCells:
                    // A chart sheet's chart: its position counts from the corner of the page's margins (see PagePainter.ChartSheet).
                    drawings.Anchors.Add(new Anchor(0, Long(pos, "x"), 0, Long(pos, "y"), 0, 0, 0, 0, true, Long(ext, "cx"), Long(ext, "cy"), shape));
                    break;
                case "absoluteAnchor" when anchor.Element(Xdr + "pos") is { } pos && ext != null:
                    var (column, columnOffset) = Cell(Long(pos, "x"), Grid.Columns, print.ScreenWidth);
                    var (row, rowOffset) = Cell(Long(pos, "y"), Grid.Rows, print.ScreenHeight);
                    drawings.Anchors.Add(Sized(print, column, columnOffset, row, rowOffset, Long(ext, "cx"), Long(ext, "cy"), shape));
                    break;
            }
        }
        return drawings.Anchors.Count > 0 ? drawings : null;
    }

    /// <summary>A sized object's anchor, its last cell where its size ends from its first corner on the screen.</summary>
    static Anchor Sized(SheetPrint print, int column, long columnOffset, int row, long rowOffset, long width, long height, XElement shape)
    {
        var (toColumn, toColumnOffset) = Cell(columnOffset + width, Grid.Columns, print.ScreenWidth, column);
        var (toRow, toRowOffset) = Cell(rowOffset + height, Grid.Rows, print.ScreenHeight, row);
        return new Anchor(column, columnOffset, row, rowOffset, toColumn, toColumnOffset, toRow, toRowOffset, true, width, height, shape);
    }

    /// <summary>
    /// The cell a distance in EMU from the start of a first cell reaches on the screen and the offset into it: a corner on
    /// the edge between two cells lies in the second.
    /// </summary>
    static (int Cell, long Offset) Cell(long emu, int count, Func<int, double> pixels, int first = 0)
    {
        var cell = first;
        var left = Math.Max(0, emu);
        while (cell < count - 1)
        {
            var size = (long)Math.Round(pixels(cell) * EmuPerPixel);
            if (left < size)
                break;
            left -= size;
            cell++;
        }
        return (cell, left);
    }

    static int Number(XElement marker, string name, int count) => (int)Math.Clamp(Long(marker.Element(Xdr + name)?.Value), 0, count - 1);

    static long Offset(XElement marker, string name) => Math.Max(0, Long(marker.Element(Xdr + name)?.Value));

    static long Long(XElement element, string attribute) => Long(element.Attribute(attribute)?.Value);

    static long Long(string? text) => long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out var value) ? value : 0;

    /// <summary>
    /// The items of an anchored object placed at a rectangle of the page in points: the shape written as PresentationML
    /// (the spreadsheet drawing's elements are those of a slide's shape tree), its transform set to the rectangle.
    /// </summary>
    public List<SceneItem> Render(Anchor anchor, SvgPaint paint, double x, double y, double width, double height)
    {
        var shape = Presentation(new XElement(anchor.Shape));
        Place(shape, x, y, width, height);
        try
        {
            var drawn = Renderer(paint);
            Live(shape);
            return drawn.RenderItems(shape, part);
        }
        catch (Exception e) when (e is InvalidDataException or System.Xml.XmlException or KeyNotFoundException or FormatException)
        {
            return [];
        }
    }

    /// <summary>
    /// The slide renderer the objects are drawn with, in Word's way: a printed page keeps lines and edges where they fall
    /// rather than on a screen's pixels, and charts take the defaults Word and Excel share (10 point texts).
    /// </summary>
    SlideRenderer Renderer(SvgPaint paint)
    {
        if (renderer is { } made && ReferenceEquals(made.Paint, paint))
            return made.Renderer;
        var package = book.Package;
        presentation = new PresentationContext(package) { Word = true };
        live.Clear();
        var workbookPart = package.FirstRelationship("/", "officeDocument")?.Target;
        var theme = workbookPart != null && package.FirstRelationship(workbookPart, "theme") is { External: false } themeLink && package.Exists(themeLink.Target)
            ? Theme.Load(package.ReadXml(themeLink.Target), themeLink.Target)
            : Theme.WordDefault();
        var colors = new Dictionary<string, string>(StringComparer.Ordinal)
        {
            ["bg1"] = "lt1", ["tx1"] = "dk1", ["bg2"] = "lt2", ["tx2"] = "dk2",
            ["accent1"] = "accent1", ["accent2"] = "accent2", ["accent3"] = "accent3", ["accent4"] = "accent4",
            ["accent5"] = "accent5", ["accent6"] = "accent6", ["hlink"] = "hlink", ["folHlink"] = "folHlink",
        };
        var drawn = new SlideRenderer(new SlideContext(presentation, part, theme, colors), paint);
        renderer = (paint, drawn);
        return drawn;
    }

    /// <summary>Gives the charts of an object the values of their cells (see ChartValues), each chart part once.</summary>
    void Live(XElement shape)
    {
        var package = book.Package;
        foreach (var chart in shape.Descendants(Ns.C + "chart"))
        {
            if (presentation == null || chart.Attribute(Ns.R + "id")?.Value is not { } id || package.Relationship(part, id) is not { External: false } link
                || !package.Exists(link.Target) || !live.Add(link.Target))
                continue;
            try
            {
                ChartValues.Fill(presentation.Load(link.Target), sheet);
            }
            catch (System.Xml.XmlException)
            {
            }
        }
    }

    /// <summary>The spreadsheet drawing's elements renamed into PresentationML, whose shapes they mirror.</summary>
    static XElement Presentation(XElement shape)
    {
        foreach (var element in shape.DescendantsAndSelf())
        {
            if (element.Name.Namespace == Xdr)
                element.Name = Ns.P + element.Name.LocalName;
        }
        return shape;
    }

    /// <summary>Sets a shape's offset and size (a graphic frame's own transform, a group's or shape's in its properties).</summary>
    static void Place(XElement element, double x, double y, double w, double h)
    {
        XElement? xfrm;
        if (element.Name == Ns.P + "graphicFrame")
        {
            xfrm = element.Element(Ns.P + "xfrm");
            if (xfrm == null)
                element.Add(xfrm = new XElement(Ns.P + "xfrm"));
        }
        else
        {
            var name = element.Name == Ns.P + "grpSp" ? Ns.P + "grpSpPr" : Ns.P + "spPr";
            var properties = element.Element(name);
            if (properties == null)
                element.Add(properties = new XElement(name));
            xfrm = properties.Element(Ns.A + "xfrm");
            if (xfrm == null)
                properties.AddFirst(xfrm = new XElement(Ns.A + "xfrm"));
        }
        xfrm.Element(Ns.A + "off")?.Remove();
        xfrm.Element(Ns.A + "ext")?.Remove();
        xfrm.AddFirst(new XElement(Ns.A + "off", new XAttribute("x", (long)Math.Round(x * EmuPerPoint)), new XAttribute("y", (long)Math.Round(y * EmuPerPoint))),
            new XElement(Ns.A + "ext", new XAttribute("cx", (long)Math.Round(w * EmuPerPoint)), new XAttribute("cy", (long)Math.Round(h * EmuPerPoint))));
    }

    /// <summary>An offset into a column or row in printer pixels: as much of the printed cell as the EMU are of it on the screen.</summary>
    public static double Offset(long emu, int printed, double screen) => screen <= 0 ? 0 : Math.Min(printed, emu / EmuPerPixel * printed / screen);

    /// <summary>A size in EMU in printer pixels: its own size on paper, scaled with the sheet (d-objects, d-extent X7).</summary>
    public static double Size(long emu, int scale) => emu / EmuPerPoint / Paper.Point * scale / 100;
}
