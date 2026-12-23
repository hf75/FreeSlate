using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Drawing;
using FreeSlate.Html;
using FreeSlate.Opc;
using FreeSlate.Pptx;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Printing;

namespace FreeSlate.Xlsx.Painting;

/// <summary>
/// A sheet's drawing (ECMA-376 Part 1, 20.5): its pictures, shapes, text boxes, groups, connectors and charts, drawn by
/// the slide renderer as the PresentationML shapes they are written like, each where its anchor puts it on the page.
/// A hidden object is left out, on paper also one that does not print with the sheet (fPrintsWithSheet), as Excel leaves
/// them out of what prints (tests/corpus/xlsx/print/d-extent).
/// </summary>
sealed class SheetDrawings
{
    static readonly XNamespace Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

    /// <summary>English Metric Units in a pixel at 96 to the inch, and in a point.</summary>
    const double EmuPerPixel = 9525, EmuPerPoint = 12700;

    /// <summary>
    /// An anchored object, the one at Index among those of the sheet (Worksheet.Drawings): the cell its first corner lies in with the offset into it (EMU), and the cell its last corner
    /// lies in with the offset into that. A sized object (one anchored by one cell or by its position) keeps its size,
    /// Width by Height in EMU, wherever its cells print; its last cell is where that size ends on the screen.
    /// </summary>
    public sealed record Anchor(int Column, long ColumnOffset, int Row, long RowOffset, int ToColumn, long ToColumnOffset, int ToRow, long ToRowOffset,
        bool Sized, long Width, long Height, XElement Shape, int Index = 0);

    readonly Workbook book;
    readonly Worksheet sheet;
    readonly string part;
    (SvgPaint Paint, SlideRenderer Renderer)? renderer;
    PresentationContext? presentation;

    /// <summary>The chart parts given the values of their cells for the renderer's context (see ChartValues).</summary>
    readonly HashSet<string> live = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>What keeps the pictures the drawn objects name (see Rendering.Pictures), for the scenes that show them.</summary>
    public object? Pictures => presentation != null ? Rendering.Pictures.Taken(presentation) : null;

    /// <summary>The slicers and timelines among the objects; null where there are none.</summary>
    public Slicers.SlicerPanels? Panels { get; private init; }

    /// <summary>The anchored objects in the order they are drawn, the later over the earlier.</summary>
    public List<Anchor> Anchors { get; } = [];

    SheetDrawings(Worksheet sheet, string part)
    {
        book = sheet.Workbook;
        this.sheet = sheet;
        this.part = part;
    }

    /// <summary>What draws shapes made for a sheet, whose pictures are those another part of the workbook names.</summary>
    public static SheetDrawings Of(Worksheet sheet, string part) => new(sheet, part);

    /// <summary>A rectangle with a fill and an outline (a:ln) for <see cref="Render"/>.</summary>
    public static XElement Rectangle(XElement fill, XElement line) => new(Xdr + "sp",
        new XElement(Xdr + "nvSpPr", new XElement(Xdr + "cNvPr", new XAttribute("id", 1), new XAttribute("name", "")), new XElement(Xdr + "cNvSpPr")),
        new XElement(Xdr + "spPr", new XElement(Ns.A + "prstGeom", new XAttribute("prst", "rect"), new XElement(Ns.A + "avLst")), fill, line));

    /// <summary>A sheet's drawing, or null for a sheet without one or without an object that prints.</summary>
    public static SheetDrawings? Read(SheetDevice device)
    {
        var sheet = device.Sheet;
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
        // What an alternative of a slicer says goes when the shape is taken that stands for it.
        var panels = Slicers.SlicerPanels.Read(sheet, document);
        MarkupCompatibility.Process(document, chartEx: true);
        var drawings = new SheetDrawings(sheet, relationship.Target) { Panels = panels };
        var index = -1;
        foreach (var anchor in document.Root?.Elements() ?? [])
        {
            if (anchor.Name.LocalName is "twoCellAnchor" or "oneCellAnchor" or "absoluteAnchor")
                index++;
            var shape = anchor.Elements().FirstOrDefault(e => e.Name.LocalName is "sp" or "pic" or "graphicFrame" or "grpSp" or "cxnSp");
            if (shape == null || device.OnPaper && anchor.Element(Xdr + "clientData")?.Attribute("fPrintsWithSheet")?.Value is "0" or "false"
                || shape.Descendants().FirstOrDefault(e => e.Name.LocalName == "cNvPr")?.Attribute("hidden")?.Value is "1" or "true")
                continue;
            var from = anchor.Element(Xdr + "from");
            var to = anchor.Element(Xdr + "to");
            var ext = anchor.Element(Xdr + "ext");
            var had = drawings.Anchors.Count;
            switch (anchor.Name.LocalName)
            {
                case "twoCellAnchor" when from != null && to != null:
                    drawings.Anchors.Add(new Anchor(Number(from, "col", Grid.Columns), Offset(from, "colOff"), Number(from, "row", Grid.Rows), Offset(from, "rowOff"),
                        Number(to, "col", Grid.Columns), Offset(to, "colOff"), Number(to, "row", Grid.Rows), Offset(to, "rowOff"), false, 0, 0, shape));
                    break;
                case "oneCellAnchor" when from != null && ext != null:
                    drawings.Anchors.Add(Sized(device, Number(from, "col", Grid.Columns), Offset(from, "colOff"), Number(from, "row", Grid.Rows), Offset(from, "rowOff"),
                        Long(ext, "cx"), Long(ext, "cy"), shape));
                    break;
                case "absoluteAnchor" when anchor.Element(Xdr + "pos") is { } pos && ext != null && !sheet.HasCells:
                    // A chart sheet's chart: its position counts from the corner of the page's margins (see PagePainter.ChartSheet).
                    drawings.Anchors.Add(new Anchor(0, Long(pos, "x"), 0, Long(pos, "y"), 0, 0, 0, 0, true, Long(ext, "cx"), Long(ext, "cy"), shape));
                    break;
                case "absoluteAnchor" when anchor.Element(Xdr + "pos") is { } pos && ext != null:
                    var (column, columnOffset) = Cell(Long(pos, "x"), Grid.Columns, device.ScreenWidth);
                    var (row, rowOffset) = Cell(Long(pos, "y"), Grid.Rows, device.ScreenHeight);
                    drawings.Anchors.Add(Sized(device, column, columnOffset, row, rowOffset, Long(ext, "cx"), Long(ext, "cy"), shape));
                    break;
            }
            if (drawings.Anchors.Count > had)
                drawings.Anchors[^1] = drawings.Anchors[^1] with { Index = index };
        }
        return drawings.Anchors.Count > 0 ? drawings : null;
    }

    /// <summary>A sized object's anchor, its last cell where its size ends from its first corner on the screen.</summary>
    static Anchor Sized(SheetDevice device, int column, long columnOffset, int row, long rowOffset, long width, long height, XElement shape)
    {
        var (toColumn, toColumnOffset) = Cell(columnOffset + width, Grid.Columns, device.ScreenWidth, column);
        var (toRow, toRowOffset) = Cell(rowOffset + height, Grid.Rows, device.ScreenHeight, row);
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

    /// <summary>The objects as they were rendered last for a window, by their indexes.</summary>
    readonly Dictionary<int, (double Width, double Height, double Screen, List<SceneItem> Drawn)> shown = [];

    /// <summary>
    /// The items of an anchored object for a window: at a size in points, from the page's corner on, kept until another
    /// size is asked for; <paramref name="screen"/> is how many of the screen's pixels their CSS pixels are.
    /// </summary>
    public List<SceneItem> Shown(Anchor anchor, SvgPaint paint, double width, double height, double screen)
    {
        if (shown.TryGetValue(anchor.Index, out var had) && had.Width == width && had.Height == height && had.Screen == screen)
            return had.Drawn;
        Renderer(paint);
        presentation!.Screen = screen;
        var drawn = Render(anchor, paint, 0, 0, width, height);
        shown[anchor.Index] = (width, height, screen, drawn);
        return drawn;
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
        presentation = new PresentationContext(package) { Word = true, Excel = true, Culture = Language(book.Culture) };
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

    /// <summary>The language of the words Excel puts into charts and of their numbers: the workbook's, as in its cells.</summary>
    static CultureInfo Language(Culture culture)
    {
        try
        {
            return CultureInfo.GetCultureInfo(culture.Name);
        }
        catch (CultureNotFoundException)
        {
            // A runtime without language data.
            return CultureInfo.CurrentCulture;
        }
    }

    /// <summary>Gives the charts of an object the values of their cells (see ChartValues), each chart part once.</summary>
    void Live(XElement shape)
    {
        var package = book.Package;
        foreach (var chart in shape.Descendants().Where(e => e.Name == Ns.C + "chart" || e.Name == Charts.ExtendedXml.Cx + "chart"))
        {
            if (presentation == null || chart.Attribute(Ns.R + "id")?.Value is not { } id || package.Relationship(part, id) is not { External: false } link
                || !package.Exists(link.Target) || !live.Add(link.Target))
                continue;
            try
            {
                if (chart.Name == Ns.C + "chart")
                    ChartValues.Fill(presentation.Load(link.Target), sheet);
                else
                    ExtendedValues.Fill(presentation.Load(link.Target), sheet);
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

    /// <summary>EMU in pixels of the screen at 100 percent.</summary>
    public static double Pixels(long emu) => emu / EmuPerPixel;

    /// <summary>An offset into a column or row in printer pixels: as much of the printed cell as the EMU are of it on the screen.</summary>
    public static double Offset(long emu, int printed, double screen) => screen <= 0 ? 0 : Math.Min(printed, emu / EmuPerPixel * printed / screen);

    /// <summary>A size in EMU in a device's pixels: its own size on paper, scaled with the sheet (d-objects, d-extent X7), and on the screen.</summary>
    public static double Size(long emu, SheetDevice device) =>
        device.OnPaper ? emu / EmuPerPoint / device.Point * device.Percent / 100 : emu / EmuPerPixel * device.Percent / 100;
}
