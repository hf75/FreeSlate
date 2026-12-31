using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Charts.Looks;

/// <summary>
/// The two parts beside a chart that say which style it has and which colors it takes in turn. Excel gives what is added to the chart later the looks they tell, and has a style replaced by another keep what
/// somebody changed by hand: what looks otherwise than they say. They are written from the engine's own table.
/// </summary>
static class LookPart
{
    /// <summary>The pieces of a chart a style tells the looks of, in the order the schema has them; all have to be there.</summary>
    static readonly string[] pieces =
    [
        "axisTitle", "categoryAxis", "chartArea", "dataLabel", "dataLabelCallout", "dataPoint", "dataPoint3D", "dataPointLine", "dataPointMarker", "dataPointMarkerLayout", "dataPointWireframe", "dataTable", "downBar",
        "dropLine", "errorBar", "floor", "gridlineMajor", "gridlineMinor", "hiLoLine", "leaderLine", "legend", "plotArea", "plotArea3D", "seriesAxis", "seriesLine", "title", "trendline", "trendlineLabel", "upBar",
        "valueAxis", "wall",
    ];

    const string Auto = "<cs:styleClr val=\"auto\"/>";

    static string Reference(string name, string index, string inside) => inside.Length == 0 ? $"<cs:{name} idx=\"{index}\"/>" : $"<cs:{name} idx=\"{index}\">{inside}</cs:{name}>";

    /// <summary>The part of a style.</summary>
    public static string Style(int number)
    {
        var text = new StringBuilder($"<cs:chartStyle xmlns:cs=\"{ExtendedMarkup.StyleNamespace}\" xmlns:a=\"{ChartMarkup.A}\" id=\"{number.ToString(CultureInfo.InvariantCulture)}\">");
        foreach (var piece in pieces)
        {
            // Labels in balloons look as the others do.
            var named = piece == "dataLabelCallout" ? "dataLabel" : piece;
            var look = LookTable.Shape(named, number) ?? "none ln()";
            if (piece == "dataPointMarkerLayout")
            {
                var (symbol, size) = Marker(number);
                text.Append("<cs:dataPointMarkerLayout").Append(symbol is null or "none" ? "" : $" symbol=\"{(symbol == "turns" ? "diamond" : symbol)}\"").Append(size == null ? "" : $" size=\"{size}\"").Append("/>");
                continue;
            }
            var shape = LookWords.Shape(piece == "dataPointMarker" ? MarkerLook(look) : look);
            // A reference that names the color of a point's place, or the first one of the chart, gives phClr its color: without it the points are black (measured).
            static bool Names(XElement? element, string color) => element?.Descendants().Any(e => (string?)e.Attribute("val") == color) == true;
            static string Placed(XElement? element) => Names(element, "phClr") ? Auto : Names(element, "first") ? "<cs:styleClr val=\"0\"/>" : "";
            var (fill, line, effects) = (Says(shape.Fill) ? shape.Fill : null, Says(shape.Line?.Elements().FirstOrDefault()) ? shape.Line : null, shape.Effects);
            text.Append($"<cs:{piece}>").Append(Reference("lnRef", "0", Placed(line))).Append(Reference("fillRef", shape.ThemeFill.ToString(CultureInfo.InvariantCulture), shape.ThemeFill > 0 ? Auto : Placed(fill)))
                .Append(Reference("effectRef", shape.ThemeEffects.ToString(CultureInfo.InvariantCulture), shape.ThemeEffects > 0 ? Auto : Placed(effects)));
            var letters = LookTable.Letters(named, number) is { } told ? LookWords.Letters(told) : default;
            var font = letters.Letters?.Element(A + "latin") is { } latin && (string?)latin.Attribute("typeface") == "+mj-lt" ? "major" : "minor";
            var color = letters.Letters?.Element(A + "solidFill")?.Elements().First();
            text.Append(Reference("fontRef", font, color == null ? "<a:schemeClr val=\"tx1\"/>" : Placed(letters.Letters) is { Length: > 0 } place ? place : Said(color)));
            var parts = new[] { fill, line, effects, shape.Scene, shape.Form }.OfType<XElement>().ToList();
            if (parts.Count > 0)
                text.Append("<cs:spPr>").AppendJoin("", parts.Select(Said)).Append("</cs:spPr>");
            if (letters.Letters is { } looks)
            {
                text.Append("<cs:defRPr").Append(string.Concat(looks.Attributes().Where(a => a.Name.LocalName is "sz" or "cap" or "spc" or "normalizeH" || a.Name.LocalName is "b" or "i" && a.Value == "1" || a.Name.LocalName == "kern" && number < 366)
                    .Select(a => $" {a.Name.LocalName}=\"{a.Value}\"")));
                // A color that belongs to the place, and all that is no plain color, is said here.
                var inside = string.Concat(looks.Elements().Where(e => e.Name.LocalName is "gradFill" or "effectLst" || e.Name.LocalName == "solidFill" && Placed(e).Length > 0
                    || e.Name.LocalName == "latin" && (string?)e.Attribute("typeface") is { } face && face[0] != '+').Select(Said));
                text.Append(inside.Length == 0 ? "/>" : $">{inside}</cs:defRPr>");
            }
            if (piece.StartsWith("dataLabel", StringComparison.Ordinal))
                text.Append("<cs:bodyPr rot=\"").Append(letters.Upright ? "-5400000" : "0").Append("\" spcFirstLastPara=\"1\" vertOverflow=\"").Append(letters.Clipped ? "clip\" horzOverflow=\"clip" : "ellipsis")
                    .Append("\" vert=\"horz\" wrap=\"square\" lIns=\"38100\" tIns=\"19050\" rIns=\"38100\" bIns=\"19050\" anchor=\"ctr\" anchorCtr=\"1\"><a:spAutoFit/></cs:bodyPr>");
            else if (piece is "categoryAxis" or "valueAxis" or "seriesAxis")
                text.Append("<cs:bodyPr rot=\"-60000000\" vert=\"horz\"/>");
            text.Append($"</cs:{piece}>");
        }
        return text.Append("</cs:chartStyle>").ToString();
    }

    static readonly XNamespace A = ChartMarkup.A;

    static bool Says(XElement? fill) => fill != null && fill.Name.LocalName != "noFill";

    /// <summary>The sign a style gives the points of a line, "turns" for one after the other, and its size; null for what it leaves to Excel.</summary>
    public static (string? Symbol, string? Size) Marker(int number) => LookTable.Shape("dataPointMarker", number) is { } look && look.Split(' ', 3) is [var symbol, var size, ..]
        ? (symbol == "auto" ? null : symbol, char.IsAsciiDigit(size[0]) ? size : null) : (null, null);

    /// <summary>The look of the signs, behind what tells their form and their size.</summary>
    public static string MarkerLook(string look) => look.Split(' ', 3) is [_, var size, var rest] && (size == "-" || char.IsAsciiDigit(size[0])) ? rest : "ph ln(0.75 ph)";

    /// <summary>Markup as text, by the prefix the part has for its namespace.</summary>
    static string Said(XElement element)
    {
        var start = $"<a:{element.Name.LocalName}{string.Concat(element.Attributes().Where(a => !a.IsNamespaceDeclaration).Select(a => $" {a.Name.LocalName}=\"{(a.Value == "first" ? "phClr" : a.Value)}\""))}";
        return element.HasElements ? $"{start}>{string.Concat(element.Elements().Select(Said))}</a:{element.Name.LocalName}>" : start + "/>";
    }

    // --- Beside the chart -----------------------------------------------------------------------------------------------

    static Opc.Relationship? Link(Workbook book, string chart, string type) =>
        book.Package.Relationships(chart).FirstOrDefault(r => r.Type == type && !r.External) is { } link && book.Package.Exists(link.Target) ? link : null;

    static int? Number(Workbook book, string chart, string type) =>
        Link(book, chart, type) is { } link && int.TryParse((string?)book.Parts.Find(link.Target)?.Root?.Attribute("id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var id) ? id : null;

    /// <summary>The numbers of the style and of the colors a chart's parts name; null for parts it does not have.</summary>
    public static (int? Style, int? Colors) Of(Workbook book, string chart) => (Number(book, chart, ExtendedMarkup.StyleRelationship), Number(book, chart, ExtendedMarkup.ColorsRelationship));

    /// <summary>Gives a chart the parts of a style and of colors in the place of those it has; null takes them away.</summary>
    public static void Give(Workbook book, string chart, int? style, int? colors)
    {
        Put(style?.ToString(CultureInfo.InvariantCulture), ExtendedMarkup.StyleRelationship, "/xl/charts/style", ExtendedMarkup.StyleContentType, () => ChartHost.Part(book.Host, Style(style!.Value), style.Value));
        Put(colors?.ToString(CultureInfo.InvariantCulture), ExtendedMarkup.ColorsRelationship, "/xl/charts/colors", ExtendedMarkup.ColorsContentType, () => LookColors.Part(colors!.Value));

        void Put(string? number, string type, string prefix, string content, Func<string> make)
        {
            // Charts that were copied share their parts: another chart's stay what they are.
            if (Link(book, chart, type) is { } had)
            {
                if (number != null && Number(book, chart, type)?.ToString(CultureInfo.InvariantCulture) == number)
                    return;
                SheetParts.Remove(book.Package, chart, had);
            }
            if (number != null)
                SheetParts.Add(book.Package, chart, SheetParts.Free(book.Package, prefix, ".xml"), Encoding.UTF8.GetBytes(make()), type, content);
        }
    }
}
