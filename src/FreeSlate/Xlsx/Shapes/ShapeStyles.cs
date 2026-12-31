using System.Xml.Linq;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Shapes;

/// <summary>
/// The styles of shapes and lines that have numbers (MsoShapeStyleIndex): eleven rows of seven for shapes, three of seven for lines, each in the text's color and the six accents (measured: questions/vba/vbaexcel3/03-effects,
/// ShapeStyles).
/// </summary>
static class ShapeStyles
{
    static readonly XNamespace A = Dml.A, Xdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

    static readonly string[] Colors = ["dk1", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"];

    public const int ShapeCount = 77, FirstLine = 10001, LineCount = 21, BackgroundCount = 12;

    static XElement Scheme(string color, params ReadOnlySpan<(string Name, int Value)> parts)
    {
        var made = new XElement(A + "schemeClr", new XAttribute("val", color));
        foreach (var (name, value) in parts)
            made.Add(new XElement(A + name, new XAttribute("val", Dml.Text(value))));
        return made;
    }

    static XElement Reference(string name, string index, XElement color) => new(A + name, new XAttribute("idx", index), color);

    /// <summary>The first six rows: the places in the theme's lists of lines, fills and effects, and the colors of the line and the letters where they are not the row's own.</summary>
    static readonly (int Line, int Fill, int Effect, string? LineColor, string? FillColor, string Letters)[] Rows =
        [(2, 1, 0, null, "lt1", "dk1"), (2, 1, 0, "shade", null, "lt1"), (3, 1, 1, "lt1", null, "lt1"), (1, 2, 1, null, null, "dk1"), (1, 3, 2, null, null, "lt1"), (0, 3, 3, null, null, "lt1")];

    /// <summary>The style beside a shape's properties, and the fill and the line said in them; null for a number that has none.</summary>
    static (XElement Style, XElement? Fill, XElement? Line)? Of(int number)
    {
        if (number is >= FirstLine and < FirstLine + LineCount)
        {
            var (thick, color) = ((number - FirstLine) / 7, Colors[(number - FirstLine) % 7]);
            return (new XElement(Xdr + "style", Reference("lnRef", (thick + 1).ToString(System.Globalization.CultureInfo.InvariantCulture), Scheme(color)), Reference("fillRef", "0", Scheme(color)),
                Reference("effectRef", thick.ToString(System.Globalization.CultureInfo.InvariantCulture), Scheme(color)), Reference("fontRef", "minor", Scheme("tx1"))), null, null);
        }
        if (number is < 1 or > ShapeCount)
            return null;
        var (row, own) = ((number - 1) / 7, Colors[(number - 1) % 7]);
        if (row < Rows.Length)
        {
            var (line, fill, effect, lineColor, fillColor, letters) = Rows[row];
            static string Text(int value) => value.ToString(System.Globalization.CultureInfo.InvariantCulture);
            return (new XElement(Xdr + "style", Reference("lnRef", Text(line), lineColor == "shade" ? Scheme(own, ("shade", 15000)) : Scheme(lineColor ?? own)), Reference("fillRef", Text(fill), Scheme(fillColor ?? own)),
                Reference("effectRef", Text(effect), Scheme(own)), Reference("fontRef", "minor", Scheme(letters))), null, null);
        }
        static XElement None(string name) => new(A + name, new XAttribute("idx", "0"), new XElement(A + "scrgbClr", new XAttribute("r", "0"), new XAttribute("g", "0"), new XAttribute("b", "0")));
        var style = new XElement(Xdr + "style", None("lnRef"), None("fillRef"), None("effectRef"), Reference("fontRef", "minor", Scheme(row < 8 ? own : "lt1")));
        var noFill = new XElement(A + "noFill");
        var noLine = new XElement(A + "ln", new XElement(A + "noFill"));
        XElement Stop(int position, XElement color) => new(A + "gs", new XAttribute("pos", Dml.Text(position)), color);
        XElement End(string name) => new(A + name, new XAttribute("type", "none"), new XAttribute("w", "med"), new XAttribute("len", "med"));
        return row switch
        {
            6 => (style, noFill, noLine),
            7 => (style, noFill, new XElement(A + "ln", new XAttribute("w", "9525"), new XAttribute("cap", "flat"), new XAttribute("cmpd", "sng"), new XAttribute("algn", "ctr"), new XElement(A + "solidFill", Scheme(own)),
                new XElement(A + "prstDash", new XAttribute("val", "solid")), new XElement(A + "round"), End("headEnd"), End("tailEnd"))),
            8 => (style, new XElement(A + "solidFill", Scheme(own, ("alpha", 50000))), noLine),
            9 => (style, new XElement(A + "solidFill", Scheme(own)), noLine),
            _ => (style, new XElement(A + "gradFill", new XAttribute("flip", "none"), new XAttribute("rotWithShape", "1"),
                new XElement(A + "gsLst", Stop(0, Scheme(own, ("lumMod", 67000))), Stop(48000, Scheme(own, ("lumMod", 97000), ("lumOff", 3000))), Stop(100000, Scheme(own, ("lumMod", 60000), ("lumOff", 40000)))),
                new XElement(A + "lin", new XAttribute("ang", "16200000"), new XAttribute("scaled", "1")), new XElement(A + "tileRect")), noLine),
        };
    }

    static XElement? Child(XElement shape, string name) => shape.Elements().FirstOrDefault(e => e.Name.LocalName == name);

    /// <summary>Gives a shape a style; its own fill, line, effects and depth go.</summary>
    /// <returns>Whether there is one of the number.</returns>
    public static bool Apply(XElement shape, int number)
    {
        if (Of(number) is not { } made || Child(shape, "spPr") is not { } properties)
            return false;
        properties.Elements().Where(e => Dml.IsFill(e) || e.Name.LocalName is "ln" or "effectLst" or "effectDag" or "scene3d" or "sp3d" or "extLst").Remove();
        if (made.Fill != null)
            Dml.Put(properties, made.Fill, Dml.ShapeOrder);
        if (made.Line != null)
            Dml.Put(properties, made.Line, Dml.ShapeOrder);
        Child(shape, "style")?.Remove();
        // On a slide it is named in the slide's namespace.
        properties.AddAfterSelf(shape.Name.Namespace == Ns.P ? new XElement(Ns.P + "style", made.Style.Elements()) : made.Style);
        return true;
    }

    static string Plain(XElement? element) => element == null ? "" : element.Name.LocalName + "(" + string.Join(",", element.Attributes().Where(a => !a.IsNamespaceDeclaration).Select(a => a.Name.LocalName + "=" + a.Value)) + string.Concat(element.Elements().Select(Plain)) + ")";

    /// <summary>The number of the style a shape has: 0 for one that has none of them, or a look of its own beside it.</summary>
    public static int Number(XElement shape)
    {
        if (Child(shape, "style") is not { } style || Child(shape, "spPr") is not { } properties)
            return 0;
        if (properties.Elements().Any(e => e.Name.LocalName is "effectLst" or "effectDag" or "scene3d" or "sp3d"))
            return 0;
        var (said, fill, line) = (Plain(style), Plain(Dml.Fill(properties)), Plain(properties.Element(A + "ln")));
        // An outline that is open has a style for lines (measured).
        return shape.Name.LocalName == "cxnSp" ? Find(FirstLine, LineCount) : Find(1, ShapeCount) is > 0 and var found ? found : Find(FirstLine, LineCount);

        int Find(int first, int count)
        {
            for (var i = first; i < first + count; i++)
            {
                if (Of(i) is { } made && Plain(made.Style) == said && Plain(made.Fill) == fill && Plain(made.Line) == line)
                    return i;
            }
            return 0;
        }
    }

    static readonly string[] Grounds = ["lt1", "lt2", "dk2", "dk1"];

    /// <summary>Fills a shape as the backgrounds of slides are (MsoBackgroundStyleIndex): one of the theme's three fills for them in one of four colors. Asked for it, Excel says 0 afterwards (measured).</summary>
    public static bool ApplyBackground(XElement shape, int number)
    {
        if (number is < 1 or > BackgroundCount || Child(shape, "style")?.Element(A + "fillRef") is not { } reference || Child(shape, "spPr") is not { } properties)
            return false;
        properties.Elements().Where(Dml.IsFill).Remove();
        reference.ReplaceWith(Reference("fillRef", (1001 + (number - 1) / 4).ToString(System.Globalization.CultureInfo.InvariantCulture), Scheme(Grounds[(number - 1) % 4])));
        return true;
    }
}
