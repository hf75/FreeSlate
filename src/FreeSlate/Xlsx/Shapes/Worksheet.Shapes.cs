using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx;

// Shapes macros can make beside those of the other commands: labels, connectors, outlines of their own, copies.
public sealed partial class Worksheet
{
    static readonly XNamespace Xdr = DrawingMarkup.DrawingNamespace, Dm = Dml.A;

    /// <summary>The kinds of straight and other connectors (MsoConnectorType), from 1 on.</summary>
    internal static readonly string[] Connectors = ["straightConnector1", "bentConnector3", "curvedConnector3"];

    /// <summary>Draws a line (kind 0) or a connector from one place to another, in points, in the look macros give it (measured: twice as wide as the one a user draws, with the theme's effects).</summary>
    internal SheetDrawing AddConnector(int kind, double fromLeft, double fromTop, double toLeft, double toTop)
    {
        var box = Points(Math.Min(fromLeft, toLeft), Math.Min(fromTop, toTop), Math.Abs(toLeft - fromLeft), Math.Abs(toTop - fromTop));
        var german = Workbook.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase);
        var name = kind switch
        {
            0 => german ? "Gerader Verbinder" : "Straight Connector",
            1 => ObjectNames.Connector(Workbook.Culture),
            2 => german ? "Verbinder: gewinkelt" : "Connector: Elbow",
            _ => german ? "Verbinder: gekrümmt" : "Connector: Curved",
        };
        return AddObject(box, null, name, (_, id, called) =>
        {
            var made = DrawingMarkup.Line(id, called, box, toLeft < fromLeft, toTop < fromTop);
            made.Element(Xdr + "spPr")!.Element(Dm + "prstGeom")!.SetAttributeValue("prst", kind == 0 ? "line" : Connectors[kind - 1]);
            made.Element(Xdr + "style")!.Element(Dm + "lnRef")!.SetAttributeValue("idx", "2");
            made.Element(Xdr + "style")!.Element(Dm + "effectRef")!.SetAttributeValue("idx", "1");
            return SheetDrawing.Dressed(made, Workbook);
        });
    }

    /// <summary>Puts a label on the sheet: a text box without a fill and a line, which is as large as its text and moves with its cell but keeps its size.</summary>
    internal SheetDrawing AddLabel(double left, double top, double width, double height)
    {
        var box = Points(left, top, width, height);
        return AddObject(box, "oneCell", ObjectNames.TextBox(Workbook.Culture), (_, id, name) =>
        {
            var made = DrawingMarkup.Shape(id, name, "rect", box, true);
            var properties = made.Element(Xdr + "spPr")!;
            properties.Elements().Where(e => Dml.IsFill(e) || e.Name.LocalName == "ln").Remove();
            properties.Add(new XElement(Dm + "noFill"));
            made.Element(Xdr + "style")!.Element(Dm + "fontRef")!.Element(Dm + "schemeClr")!.SetAttributeValue("val", "tx1");
            made.Element(Xdr + "txBody")!.Element(Dm + "bodyPr")!.Add(new XElement(Dm + "spAutoFit"));
            return SheetDrawing.Dressed(made, Workbook);
        });
    }

    /// <summary>Where cells lie on the sheet, in points.</summary>
    internal (double Left, double Top, double Width, double Height) BoxOf(RangeRef area)
    {
        var (x, y, w, h) = Area(area, new DrawingEdits.Geometry(this));
        return (x / EmuPerPoint, y / EmuPerPoint, w / EmuPerPoint, h / EmuPerPoint);
    }

    /// <summary>
    /// Gives a new picture the number behind its own and the name for it: Excel uses up a number for each picture a macro brings from a file (measured: the first one is "Picture 2" with the number 3).
    /// </summary>
    internal SheetDrawing Renumber(SheetDrawing picture)
    {
        var number = NextShape(Workbook.Parts.Read(DrawingPart!).Root!);
        picture.Edit(e =>
        {
            var named = e.Elements().First().Elements().First(p => p.Name.LocalName == "cNvPr");
            named.SetAttributeValue("id", number.ToString(CultureInfo.InvariantCulture));
            named.SetAttributeValue("name", string.Create(CultureInfo.InvariantCulture, $"{ObjectNames.Picture(Workbook.Culture)} {number - 1}"));
        });
        return Drawings[^1];
    }

    /// <summary>The pixels of all columns; those of one run have one width, which is looked up once.</summary>
    internal int[] ColumnsInPixels()
    {
        var pixels = new int[Grid.Columns];
        var before = (First: -1, Last: -1);
        for (var c = 0; c < pixels.Length; c++)
        {
            var run = Column(c) is { } found ? (found.First, found.Last) : (First: Grid.Columns, Last: Grid.Columns);
            pixels[c] = run == before ? pixels[c - 1] : ColumnPixels(c);
            before = run;
        }
        return pixels;
    }

    /// <summary>Puts a shape with an outline of points on the sheet; one that is not closed looks like a line.</summary>
    internal SheetDrawing AddOutline(IReadOnlyList<OutlineNode> nodes, bool closed, bool roomy = false)
    {
        var (geometry, left, top, width, height) = ShapeOutline.Make(nodes, closed, roomy);
        var box = Points(Math.Max(0, left), Math.Max(0, top), width, height);
        return AddObject(box, null, Workbook.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase) ? "Freihandform: Form" : "Freeform: Shape", (_, id, name) =>
        {
            var made = DrawingMarkup.Shape(id, name, "rect", box, false);
            made.Element(Xdr + "spPr")!.Element(Dm + "prstGeom")!.ReplaceWith(geometry);
            if (!closed)
            {
                var line = DrawingMarkup.Line(id, name, box, false, false).Element(Xdr + "style")!;
                line.Element(Dm + "lnRef")!.SetAttributeValue("idx", "2");
                line.Element(Dm + "effectRef")!.SetAttributeValue("idx", "1");
                made.Element(Xdr + "style")!.ReplaceWith(line);
            }
            return SheetDrawing.Dressed(made, Workbook, !closed);
        });
    }
}
