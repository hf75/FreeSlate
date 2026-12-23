using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Charts;

/// <summary>
/// The charts of the kinds Excel 2016 and 2019 brought (waterfall, funnel, treemap, sunburst, histogram, Pareto, box and
/// whisker, map) stand in parts of a sort of their own ([MS-ODRAWXML] 2.24.3): the order their pieces stand in, and reading
/// and changing what they say.
/// </summary>
static class ExtendedXml
{
    public const string Namespace = "http://schemas.microsoft.com/office/drawing/2014/chartex";
    public static readonly XNamespace Cx = Namespace;
    static readonly XNamespace A = ChartMarkup.A;

    public static readonly string[] Space = ["chartData", "chart", "spPr", "txPr", "clrMapOvr", "fmtOvrs", "printSettings", "extLst"];
    public static readonly string[] Body = ["title", "plotArea", "legend", "extLst"];

    /// <summary>The pieces of a title, of a legend (which has no text) and of an axis' title.</summary>
    public static readonly string[] Title = ["tx", "spPr", "txPr", "offset", "extLst"];
    public static readonly string[] Plot = ["plotAreaRegion", "axis", "spPr", "extLst"];
    public static readonly string[] Region = ["plotSurface", "series", "extLst"];
    public static readonly string[] Series = ["tx", "spPr", "valueColors", "valueColorPositions", "dataPt", "dataLabels", "dataId", "layoutPr", "axisId", "extLst"];
    public static readonly string[] Layout = ["parentLabelLayout", "regionLabelLayout", "visibility", "aggregation", "binning", "geography", "statistics", "subtotals", "extLst"];
    public static readonly string[] Labels = ["numFmt", "spPr", "txPr", "visibility", "separator", "dataLabel", "dataLabelHidden", "extLst"];
    public static readonly string[] Axis =
        ["catScaling", "valScaling", "title", "units", "majorGridlines", "minorGridlines", "majorTickMarks", "minorTickMarks", "tickLabels", "numFmt", "spPr", "txPr", "extLst"];
    public static readonly string[] Data = ["strDim", "numDim", "extLst"];
    public static readonly string[] Dimension = ["f", "nf", "lvl"];

    /// <summary>The line of the sums over the columns of a Pareto chart is a series that belongs to another one.</summary>
    const string ParetoLine = "paretoLine";

    public static string? LayoutOf(XElement? series) => (string?)series?.Attribute("layoutId");

    public static bool IsParetoLine(XElement series) => LayoutOf(series) == ParetoLine;

    /// <summary>The series of a plot area's region in their order, without the line of a Pareto chart.</summary>
    public static IEnumerable<XElement> SeriesOf(XElement? region) => region?.Elements(Cx + "series").Where(s => !IsParetoLine(s)) ?? [];

    /// <summary>What a series is drawn as; the columns of a histogram with a line of sums are a Pareto chart.</summary>
    public static ChartKind KindOf(XElement? region) => LayoutOf(SeriesOf(region).FirstOrDefault()) switch
    {
        "waterfall" => ChartKind.Waterfall,
        "funnel" => ChartKind.Funnel,
        "treemap" => ChartKind.Treemap,
        "sunburst" => ChartKind.Sunburst,
        "clusteredColumn" => region!.Elements(Cx + "series").Any(IsParetoLine) ? ChartKind.Pareto : ChartKind.Histogram,
        "boxWhisker" => ChartKind.BoxWhisker,
        "regionMap" => ChartKind.RegionMap,
        _ => ChartKind.Other,
    };

    /// <summary>
    /// The number of a series, which gives it its color: its place among all, the lines of sums with them, or the one it says
    /// it had before others were taken out (measured: the second box of two keeps its color by formatIdx="1" when it is left
    /// alone).
    /// </summary>
    public static int IndexOf(XElement series) => SheetSections.Number(series, "formatIdx") is { } own and >= 0 and < 1 << 20 ? (int)own : series.ElementsBeforeSelf(Cx + "series").Count();

    /// <summary>The data a series is made of: the element of chartData its number names.</summary>
    public static XElement? DataOf(XElement series)
    {
        var id = (string?)series.Element(Cx + "dataId")?.Attribute("val");
        return id == null ? null : series.Document?.Root?.Element(Cx + "chartData")?.Elements(Cx + "data").FirstOrDefault(d => (string?)d.Attribute("id") == id);
    }

    /// <summary>The cells of a series' values, or of its categories: the dimension of its data that holds them. A map may have words for values.</summary>
    public static XElement? DimensionOf(XElement? data, bool categories) => categories
        ? data?.Elements(Cx + "strDim").FirstOrDefault(d => (string?)d.Attribute("type") is "cat" or null)
        : data?.Elements(Cx + "numDim").FirstOrDefault(d => (string?)d.Attribute("type") is "val" or "size" or "colorVal") ?? data?.Elements(Cx + "numDim").FirstOrDefault()
          ?? data?.Elements(Cx + "strDim").FirstOrDefault(d => (string?)d.Attribute("type") == "colorStr");

    /// <summary>What a kind calls its values: a size, a color, or just a value.</summary>
    public static string ValueType(ChartKind kind) => kind switch { ChartKind.Treemap or ChartKind.Sunburst => "size", ChartKind.RegionMap => "colorVal", _ => "val" };

    /// <summary>
    /// The text of a title or of a series' name; null where there is none. A title may have its words with the letters alone
    /// (measured: Excel shows those of a run in <c>cx:txPr</c> without <c>cx:tx</c>, as the titles of some files stand).
    /// </summary>
    public static string? TextOf(XElement? parent)
    {
        if (parent?.Element(Cx + "tx") is not { } text)
        {
            var written = parent?.Name.LocalName == "title" ? parent.Element(Cx + "txPr")?.Elements(A + "p").Where(p => p.Element(A + "r") != null).ToList() : null;
            return written is { Count: > 0 } ? string.Join("\n", written.Select(p => string.Concat(p.Elements(A + "r").Select(r => r.Element(A + "t")?.Value)))) : null;
        }
        return text.Element(Cx + "rich") is { } rich
            ? string.Join("\n", rich.Elements(A + "p").Select(p => string.Concat(p.Elements().Select(e => e.Name.LocalName == "br" ? "\n" : e.Element(A + "t")?.Value ?? ""))))
            : text.Element(Cx + "txData")?.Element(Cx + "v")?.Value;
    }

    /// <summary>The order of what a piece with letters is made of.</summary>
    public static string[] OrderOf(XElement piece) => piece.Name.LocalName switch { "axis" => Axis, "dataLabels" or "dataLabel" => Labels, "chartSpace" => Space, _ => Title };

    /// <summary>
    /// Brings the letters beside a text into the form Excel reads: a text of its own written out with them (it takes the
    /// text from there: a title whose letters came without it lost its words), else the look of what it makes up. Of a title
    /// without a text it does not make the words up once its letters are set, so that they have to be written, too, which
    /// takes the language of the workbook, and as the title's text, where Excel puts them when it saves such a file.
    /// </summary>
    public static void WriteOut(XElement piece, Culture? culture = null)
    {
        if (piece.Element(Cx + "txPr") is not { } body)
            return;
        var said = piece.Element(Cx + "tx")?.Element(Cx + "rich") != null ? null : TextOf(piece)
            ?? (culture != null && piece.Name.LocalName == "title" ? ExtendedMarkup.TitleWords(culture, piece.Parent?.Name.LocalName == "axis") : null);
        if (said != null && piece.Name.LocalName == "title" && piece.Element(Cx + "tx") == null)
            Put(piece, Text(said, null), Title);
        if (body.Element(A + "p") is not { } line)
            body.Add(line = new XElement(A + "p"));
        if (line.Element(A + "pPr") is not { } usual)
            line.AddFirst(usual = new XElement(A + "pPr"));
        if (usual.Element(A + "defRPr") == null)
            usual.Add(new XElement(A + "defRPr"));
        var run = line.Elements(A + "r").FirstOrDefault();
        if (said == null)
        {
            if (run == null && line.Element(A + "endParaRPr") == null)
                line.Add(new XElement(A + "endParaRPr", new XAttribute("lang", "en-US")));
            return;
        }
        if (run == null)
        {
            var end = line.Element(A + "endParaRPr");
            run = new XElement(A + "r", end == null ? new XElement(A + "rPr", new XAttribute("lang", "en-US")) : new XElement(A + "rPr", end.Attributes(), end.Elements()), new XElement(A + "t"));
            end?.Remove();
            usual.AddAfterSelf(run);
        }
        body.Elements(A + "p").Skip(1).Remove();
        line.Elements().Where(e => e != run && e.Name.LocalName is "r" or "br" or "fld").Remove();
        if (run.Element(A + "t") is not { } letters)
            run.Add(letters = new XElement(A + "t"));
        letters.Value = said;
    }

    /// <summary>The cell a title or a series' name is taken from, as the part says it; null for a text of its own.</summary>
    public static string? FormulaOf(XElement? parent) => parent?.Element(Cx + "tx")?.Element(Cx + "txData")?.Element(Cx + "f")?.Value;

    /// <summary>A text, or a cell with what it shows, as a title and a series' name say it.</summary>
    public static XElement Text(string? text, string? formula) =>
        new(Cx + "tx", new XElement(Cx + "txData", formula == null ? null : new XElement(Cx + "f", formula), text == null ? null : new XElement(Cx + "v", text)));

    /// <summary>Puts a child in at its place among the names in order, in place of one the element has.</summary>
    public static void Put(XElement parent, XElement child, string[] order) => ChartXml.Put(parent, child, order);

    /// <summary>Gives a child of an element an attribute, the child made at its place; without a value the attribute goes.</summary>
    public static void Set(XElement parent, string name, string attribute, string? value, string[] order)
    {
        if (value == null)
            parent.Element(Cx + name)?.SetAttributeValue(attribute, null);
        else
            SheetSections.Child(parent, name, order).SetAttributeValue(attribute, value);
    }

    /// <summary>
    /// The format of numbers a <c>cx:numFmt</c> says, in the notation of files; null for one the numbers' cells give. These
    /// parts alone keep it in the notation of the language of the Excel that wrote them, and Excel reads it in its own
    /// (measured with a German one: it writes "0,00", and shows 9 by "0.0" as "09", as with a sign between thousands).
    /// </summary>
    public static string? FormatOf(XElement? format, Culture culture) =>
        format == null || SheetSections.Flag(format, "sourceLinked", false) || (string?)format.Attribute("formatCode") is not { } code ? null : Formats.NumberFormat.FromLocal(code, culture) ?? code;

    /// <summary>A format of numbers as these parts keep it (see <see cref="FormatOf"/>); null for that of the numbers' cells.</summary>
    public static XElement Format(string? code, Culture culture) =>
        new(Cx + "numFmt", new XAttribute("formatCode", code == null ? "General" : Formats.NumberFormat.ToLocal(code, culture)), new XAttribute("sourceLinked", code == null ? "1" : "0"));

    /// <summary>A number of an attribute that may also say "auto": null then.</summary>
    public static double? Number(XElement? element, string name) => SheetSections.Number(element, name);

    public static string Text(double value) => value.ToString("R", CultureInfo.InvariantCulture);

    public static XElement Parse(string markup)
    {
        var made = XElement.Parse($"<r xmlns:cx=\"{Namespace}\" xmlns:a=\"{ChartMarkup.A}\">{markup}</r>", LoadOptions.PreserveWhitespace).Elements().First();
        made.Remove();
        return made;
    }
}
