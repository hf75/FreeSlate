using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Painting;

namespace FreeSlate.Xlsx.Charts;

/// <summary>
/// Charts of the newer kinds as Excel begins them (measured, questions/make/37-newer-charts): the chart's part, which says
/// next to nothing of its looks, the two parts beside it that Excel takes those from, and the frame in the drawing with
/// what a program shows that does not know the kind.
/// </summary>
static class ExtendedMarkup
{
    public const string RelationshipType = "http://schemas.microsoft.com/office/2014/relationships/chartEx";
    public const string ContentType = "application/vnd.ms-office.chartex+xml";
    public const string StyleRelationship = "http://schemas.microsoft.com/office/2011/relationships/chartStyle";
    public const string StyleContentType = "application/vnd.ms-office.chartstyle+xml";
    public const string ColorsRelationship = "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle";
    public const string ColorsContentType = "application/vnd.ms-office.chartcolorstyle+xml";

    const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const string StyleNamespace = "http://schemas.microsoft.com/office/drawing/2012/chartStyle";
    const string Compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    const string Drawing = Drawings.DrawingMarkup.DrawingNamespace;

    static string Int(long value) => value.ToString(CultureInfo.InvariantCulture);

    static string Escape(string text) => ChartMarkup.Escape(text);

    /// <summary>The kinds a new chart can have here.</summary>
    public static bool Is(ChartKind kind) => kind is >= ChartKind.Waterfall and <= ChartKind.RegionMap;

    /// <summary>Whether a kind draws all its series, as box charts alone do: the others keep more than one, but show the first (measured).</summary>
    public static bool ShowsAll(ChartKind kind) => kind == ChartKind.BoxWhisker;

    public static string LayoutId(ChartKind kind) => kind switch
    {
        ChartKind.Waterfall => "waterfall", ChartKind.Funnel => "funnel", ChartKind.Treemap => "treemap", ChartKind.Sunburst => "sunburst", ChartKind.BoxWhisker => "boxWhisker", ChartKind.RegionMap => "regionMap", _ => "clusteredColumn",
    };

    /// <summary>The whole part of a new chart.</summary>
    /// <param name="name">The name that stands for a reference (see <see cref="ExtendedNames"/>).</param>
    /// <param name="shown">What the cell of a reference shows.</param>
    public static XDocument Chart(ChartKind kind, ChartSource source, Func<string, string> name, Func<string, string> shown, Culture culture)
    {
        var text = new StringBuilder($"<cx:chartSpace xmlns:a=\"{ChartMarkup.A}\" xmlns:r=\"{Relationships}\" xmlns:cx=\"{ExtendedXml.Namespace}\"><cx:chartData>");
        for (var i = 0; i < source.Series.Count; i++)
            text.Append(Data(kind, source.Series[i], i, name));
        text.Append("</cx:chartData><cx:chart>").Append(Title).Append("<cx:plotArea><cx:plotAreaRegion>");
        for (var i = 0; i < source.Series.Count; i++)
            text.Append(Series(kind, source.Series[i], kind == ChartKind.Pareto ? 2 * i : i, i, source.Series.Count == 1, name, shown, culture));
        text.Append("</cx:plotAreaRegion>").Append(Axes(kind)).Append("</cx:plotArea>").Append(Legend(kind)).Append("</cx:chart></cx:chartSpace>");
        return XDocument.Parse(text.ToString(), LoadOptions.PreserveWhitespace);
    }

    /// <summary>A title without a text, which shows Excel's word for one.</summary>
    public const string Title = "<cx:title pos=\"t\" align=\"ctr\" overlay=\"0\"/>";

    /// <summary>The cells of a series: its categories, and its values as the kind calls them; what lies along a row says so.</summary>
    public static string Data(ChartKind kind, SeriesSource series, int id, Func<string, string> name)
    {
        var along = Along(series.Values);
        string Named(string? header) => kind == ChartKind.RegionMap && header != null ? $"<cx:nf{along}>{Escape(name(header))}</cx:nf>" : "";
        string Dimension(string element, string type, string reference, string? header) => $"<cx:{element} type=\"{type}\"><cx:f{along}>{Escape(name(reference))}</cx:f>{Named(header)}</cx:{element}>";
        var places = series.Categories is { } categories ? Dimension("strDim", "cat", categories, series.CategoryName) : "";
        return $"<cx:data id=\"{Int(id)}\">" + (series.Words ? Dimension("strDim", "colorStr", series.Values, series.Name) + places : places + Dimension("numDim", ExtendedXml.ValueType(kind), series.Values, series.Name)) + "</cx:data>";
    }

    /// <summary>The attribute by which a reference says that its values lie side by side, not beneath one another.</summary>
    public static string Along(string reference) =>
        RangeRef.TryParse(ChartValues.SheetOf(ChartValues.Split(reference.Trim('(', ')'))[0]).Address, out var range) && range.Row == range.LastRow && range.LastColumn > range.Column ? " dir=\"row\"" : "";

    /// <param name="index">The number of the series among all of the chart, lines of sums with them.</param>
    /// <param name="data">The number of its data.</param>
    /// <param name="alone">Whether it is the only one: the others say their numbers, and stay hidden behind the first in most kinds.</param>
    public static string Series(ChartKind kind, SeriesSource series, int index, int data, bool alone, Func<string, string> name, Func<string, string> shown, Culture culture)
    {
        var numbered = alone || ShowsAll(kind) ? "" : $" formatIdx=\"{Int(index)}\"";
        var text = new StringBuilder($"<cx:series layoutId=\"{LayoutId(kind)}\"{(data > 0 && !ShowsAll(kind) ? " hidden=\"1\"" : "")} uniqueId=\"{Unique(data)}\"{numbered}>");
        if (series.Name is { } cell)
            text.Append($"<cx:tx><cx:txData><cx:f>{Escape(name(cell))}</cx:f><cx:v>{Escape(shown(cell))}</cx:v></cx:txData></cx:tx>");
        text.Append(Labels(kind)).Append($"<cx:dataId val=\"{Int(data)}\"/>").Append(Layout(kind, series.Categories != null, culture));
        if (kind != ChartKind.Pareto)
            return text.Append("</cx:series>").ToString();
        return text.Append("<cx:axisId val=\"1\"/></cx:series>").Append(Sums(index, data, alone)).ToString();
    }

    /// <summary>The line of the sums over the columns of a Pareto chart: a series that belongs to the one of the columns, which it names by its place.</summary>
    public static string Sums(int owner, int data, bool alone) =>
        $"<cx:series layoutId=\"paretoLine\" ownerIdx=\"{Int(owner)}\" uniqueId=\"{Unique(data + 0x1000)}\"{(alone ? "" : $" formatIdx=\"{Int(owner + 1)}\"")}><cx:axisId val=\"2\"/></cx:series>";

    /// <summary>The number a series goes by when several work on a workbook: its place in front, as Excel makes them, the rest the same for all.</summary>
    public static string Unique(int index) => $"{{{index.ToString("X8", CultureInfo.InvariantCulture)}-0001-4000-8000-000000000000}}";

    /// <summary>The labels a new series has: values outside a waterfall and in a funnel, names in a treemap and a sunburst.</summary>
    static string Labels(ChartKind kind) => kind switch
    {
        ChartKind.Waterfall or ChartKind.Funnel => Labels(LabelPlace(kind), false),
        ChartKind.Treemap or ChartKind.Sunburst => Labels(LabelPlace(kind), true),
        _ => "",
    };

    /// <summary>Where labels stand that nobody put anywhere; null where the part says nothing of it.</summary>
    public static string? LabelPlace(ChartKind kind) => kind switch { ChartKind.Waterfall => "outEnd", ChartKind.Treemap => "inEnd", ChartKind.Sunburst => "ctr", _ => null };

    public static string Labels(string? place, bool names) =>
        $"<cx:dataLabels{(place == null ? "" : $" pos=\"{place}\"")}><cx:visibility seriesName=\"0\" categoryName=\"{(names ? "1" : "0")}\" value=\"{(names ? "0" : "1")}\"/></cx:dataLabels>";

    /// <summary>What a kind says of how it lays its series out.</summary>
    /// <param name="named">Whether the series has categories: a Pareto chart sums their values then, and counts values into intervals otherwise.</param>
    public static string Layout(ChartKind kind, bool named, Culture culture) => kind switch
    {
        ChartKind.Waterfall => "<cx:layoutPr><cx:subtotals/></cx:layoutPr>",
        ChartKind.Treemap => "<cx:layoutPr><cx:parentLabelLayout val=\"overlapping\"/></cx:layoutPr>",
        ChartKind.Histogram or ChartKind.Pareto => $"<cx:layoutPr>{(kind == ChartKind.Pareto && named ? "<cx:aggregation/>" : "<cx:binning intervalClosed=\"r\"/>")}</cx:layoutPr>",
        ChartKind.BoxWhisker => "<cx:layoutPr><cx:visibility meanLine=\"0\" meanMarker=\"1\" nonoutliers=\"0\" outliers=\"1\"/><cx:statistics quartileMethod=\"exclusive\"/></cx:layoutPr>",
        // The shapes of the countries are fetched by Excel, which writes them down beside this then.
        ChartKind.RegionMap => $"<cx:layoutPr><cx:geography cultureLanguage=\"{Escape(Language(culture))}\" cultureRegion=\"{Escape(Language(culture)[(Language(culture).LastIndexOf('-') + 1)..])}\" attribution=\"Powered by Bing\"/></cx:layoutPr>",
        _ => "",
    };

    static string Language(Culture culture) => culture.Name.Contains('-', StringComparison.Ordinal) ? culture.Name : "en-US";

    /// <summary>The axes of a kind (measured): the room between its columns is a part of their width.</summary>
    public static string Axes(ChartKind kind) => kind switch
    {
        ChartKind.Funnel => Categories(1, "0.06"),
        ChartKind.Waterfall => Categories(0, "0.5") + Values(1),
        ChartKind.Histogram => Categories(0, "0") + Values(1),
        ChartKind.Pareto => Categories(0, "0") + Values(1) + SumsAxis,
        ChartKind.BoxWhisker => Categories(0, "1") + Values(1),
        _ => "",
    };

    static string Categories(int id, string gap) => $"<cx:axis id=\"{Int(id)}\"><cx:catScaling gapWidth=\"{gap}\"/><cx:tickLabels/></cx:axis>";

    static string Values(int id) => $"<cx:axis id=\"{Int(id)}\"><cx:valScaling/><cx:majorGridlines/><cx:tickLabels/></cx:axis>";

    /// <summary>The axis of the sums of a Pareto chart: up to a hundred percent.</summary>
    public const string SumsAxis = "<cx:axis id=\"2\"><cx:valScaling max=\"1\" min=\"0\"/><cx:units unit=\"percentage\"/><cx:tickLabels/></cx:axis>";

    static string Legend(ChartKind kind) => kind switch
    {
        ChartKind.Waterfall or ChartKind.Treemap => "<cx:legend pos=\"t\" align=\"ctr\" overlay=\"0\"/>",
        ChartKind.RegionMap => "<cx:legend pos=\"r\" align=\"min\" overlay=\"0\"/>",
        _ => "",
    };

    // --- The parts of the looks -----------------------------------------------------------------------------------------

    /// <summary>
    /// The colors a chart takes in turn: the theme's six accents. Excel does not open a workbook whose chart has no such part
    /// beside it, nor one without the part of its style (measured).
    /// </summary>
    public static string Colors() => $"<cs:colorStyle xmlns:cs=\"{StyleNamespace}\" xmlns:a=\"{ChartMarkup.A}\" meth=\"cycle\" id=\"10\">{string.Concat(Enumerable.Range(1, 6).Select(i => $"<a:schemeClr val=\"accent{Int(i)}\"/>"))}</cs:colorStyle>";

    /// <summary>The number of the style new charts of a kind have in Excel's gallery (measured).</summary>
    static int StyleNumber(ChartKind kind) => kind switch
    {
        ChartKind.Waterfall => 395, ChartKind.Funnel => 419, ChartKind.Treemap => 410, ChartKind.Sunburst => 381, ChartKind.BoxWhisker => 406, ChartKind.RegionMap => 494, _ => 366,
    };

    /// <summary>The pieces of a chart a style tells the looks of, in the order the schema has them; all have to be there.</summary>
    static readonly string[] Pieces =
    [
        "axisTitle", "categoryAxis", "chartArea", "dataLabel", "dataPoint", "dataPoint3D", "dataPointLine", "dataPointMarker", "dataPointWireframe", "dataTable", "downBar", "dropLine", "errorBar", "floor", "gridlineMajor",
        "gridlineMinor", "hiLoLine", "leaderLine", "legend", "plotArea", "plotArea3D", "seriesAxis", "seriesLine", "title", "trendline", "trendlineLabel", "upBar", "valueAxis", "wall",
    ];

    static string Shade(int percent) => $"<a:schemeClr val=\"tx1\"><a:lumMod val=\"{Int(percent * 1000)}\"/><a:lumOff val=\"{Int((100 - percent) * 1000)}\"/></a:schemeClr>";

    static string Solid(string color) => $"<a:solidFill>{color}</a:solidFill>";

    static string Line(int width, string color) => $"<a:ln w=\"{Int(width)}\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\">{Solid(color)}<a:round/></a:ln>";

    /// <summary>
    /// The looks of a new chart of a kind (measured from what Excel shows for them): a white area with a thin grey line,
    /// grey letters of 9 points (14 in the title), grid lines in the grey of the area's line, points in the color of their
    /// place. The names in treemaps and sunbursts are white, and white lines part their pieces.
    /// </summary>
    public static string Style(ChartKind kind)
    {
        const string Place = "<a:schemeClr val=\"phClr\"/>", Light = "<a:schemeClr val=\"lt1\"/>", Ground = "<a:schemeClr val=\"bg1\"/>";
        var parted = kind is ChartKind.Treemap or ChartKind.Sunburst;
        var text = new StringBuilder($"<cs:chartStyle xmlns:cs=\"{StyleNamespace}\" xmlns:a=\"{ChartMarkup.A}\" id=\"{Int(StyleNumber(kind))}\">");
        foreach (var piece in Pieces)
        {
            var (letters, size, look) = piece switch
            {
                "chartArea" => ("<a:schemeClr val=\"tx1\"/>", 1000, Solid(Ground) + Line(9525, Shade(15))),
                "title" => (Shade(65), 1400, ""),
                "dataLabel" => (parted ? Light : Shade(65), kind == ChartKind.RegionMap ? 850 : 900, ""),
                "categoryAxis" => (Shade(65), 900, Line(9525, Shade(15))),
                // The bands over the groups of a treemap are drawn as the title of an axis.
                "axisTitle" when kind == ChartKind.Treemap => (Light, 900, Solid("<a:schemeClr val=\"bg1\"><a:lumMod val=\"65000\"/></a:schemeClr>") + Line(19050, Ground)),
                "axisTitle" or "valueAxis" or "seriesAxis" or "legend" or "dataTable" or "trendlineLabel" => (Shade(65), 900, ""),
                "gridlineMajor" or "gridlineMinor" => ("", 0, Line(9525, Shade(15))),
                "dataPoint" => ("", 0, Solid(Place) + (parted ? Line(19050, Light) : kind == ChartKind.BoxWhisker ? $"<a:ln>{Solid(Place)}</a:ln>" : kind == ChartKind.RegionMap ? Line(3175, Ground) : "")),
                "dataPoint3D" or "dataPointMarker" => ("", 0, Solid(Place)),
                "dataPointLine" => ("", 0, $"<a:ln w=\"28575\" cap=\"rnd\">{Solid(Place)}<a:round/></a:ln>"),
                "dataPointWireframe" => ("", 0, $"<a:ln w=\"9525\" cap=\"rnd\">{Solid(Place)}<a:round/></a:ln>"),
                // The lines from column to column of a waterfall.
                "seriesLine" => ("", 0, Line(9525, "<a:srgbClr val=\"D9D9D9\"/>")),
                "dropLine" or "errorBar" or "hiLoLine" or "leaderLine" or "trendline" => ("", 0, Line(9525, Shade(35))),
                "downBar" or "upBar" => ("", 0, Solid(piece == "upBar" ? Light : Shade(65)) + Line(9525, Shade(65))),
                _ => ("", 0, ""),
            };
            // A reference that names the color of a point's place gives phClr its color: without it the points are black (measured).
            var filled = piece is "dataPoint" or "dataPoint3D" or "dataPointMarker" ? "<cs:styleClr val=\"auto\"/>" : "";
            var lined = piece is "dataPointLine" or "dataPointWireframe" || piece == "dataPoint" && kind == ChartKind.BoxWhisker ? "<cs:styleClr val=\"auto\"/>" : "";
            text.Append($"<cs:{piece}>{Reference("lnRef", "0", lined)}{Reference("fillRef", "0", filled)}{Reference("effectRef", "0", "")}{Reference("fontRef", "minor", letters.Length > 0 ? letters : "<a:schemeClr val=\"tx1\"/>")}");
            if (look.Length > 0)
                text.Append($"<cs:spPr>{look}</cs:spPr>");
            if (size > 0)
                text.Append($"<cs:defRPr sz=\"{Int(size)}\"/>");
            text.Append($"</cs:{piece}>");
        }
        return text.Append("</cs:chartStyle>").ToString();
    }

    static string Reference(string name, string index, string color) => color.Length == 0 ? $"<cs:{name} idx=\"{index}\"/>" : $"<cs:{name} idx=\"{index}\">{color}</cs:{name}>";

    // --- The frame in the drawing ---------------------------------------------------------------------------------------

    /// <summary>The version of drawings a program has to know to show a kind: the prefix and the namespace the file names it by.</summary>
    public static (string Prefix, string Namespace) Needs(ChartKind kind) => kind switch
    {
        ChartKind.Funnel => ("cx2", "http://schemas.microsoft.com/office/drawing/2015/10/21/chartex"),
        ChartKind.RegionMap => ("cx4", "http://schemas.microsoft.com/office/drawing/2016/5/10/chartex"),
        _ => ("cx1", "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex"),
    };

    /// <summary>The chart's object in the drawing, and in its place for programs that do not know the kind a box that says so.</summary>
    public static XElement Frame(ChartKind kind, int id, string name, string relationship, (long X, long Y, long Width, long Height) box, Culture culture)
    {
        var (prefix, version) = Needs(kind);
        var made = XElement.Parse($"<r xmlns:xdr=\"{Drawing}\" xmlns:a=\"{ChartMarkup.A}\"><mc:AlternateContent xmlns:mc=\"{Compatibility}\"><mc:Choice xmlns:{prefix}=\"{version}\" Requires=\"{prefix}\">"
            + $"<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"{Int(id)}\" name=\"{Escape(name)}\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic>"
            + $"<a:graphicData uri=\"{ExtendedXml.Namespace}\"><cx:chart xmlns:cx=\"{ExtendedXml.Namespace}\" xmlns:r=\"{Relationships}\" r:id=\"{relationship}\"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice>"
            + $"<mc:Fallback>{Instead(box, culture)}</mc:Fallback></mc:AlternateContent></r>", LoadOptions.PreserveWhitespace).Elements().First();
        made.Remove();
        return made;
    }

    static string Instead((long X, long Y, long Width, long Height) box, Culture culture) =>
        "<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"0\" name=\"\"/><xdr:cNvSpPr><a:spLocks noTextEdit=\"1\"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr>"
        + $"<a:xfrm><a:off x=\"{Int(box.X)}\" y=\"{Int(box.Y)}\"/><a:ext cx=\"{Int(box.Width)}\" cy=\"{Int(box.Height)}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>"
        + "<a:solidFill><a:prstClr val=\"white\"/></a:solidFill><a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"A6A6A6\"/></a:solidFill></a:ln></xdr:spPr>"
        + "<xdr:txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\"/><a:lstStyle/><a:p><a:r>"
        + $"<a:rPr lang=\"{(German(culture) ? "de-DE" : "en-US")}\" sz=\"1100\"/><a:t>{(German(culture) ? "Hier steht ein Diagramm einer Art, die dieses Programm nicht kennt. Excel zeigt es ab der Version 2016." : "A chart of a kind this program does not know stands here. Excel shows it from version 2016 on.")}</a:t>"
        + "</a:r></a:p></xdr:txBody></xdr:sp>";

    static bool German(Culture culture) => culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase);

    /// <summary>What Excel shows for the title of a chart or an axis that has no text of its own.</summary>
    public static string TitleWords(Culture culture, bool axis) => German(culture) ? axis ? "Achsentitel" : "Diagrammtitel" : axis ? "Axis Title" : "Chart Title";

    /// <summary>
    /// The box of a text whose letters are set, as Excel writes it: what does not fit is cut and ends in "…" (measured: without
    /// vertOverflow the names below an axis go on over each other in lines of their own).
    /// </summary>
    public static XElement TextBody() => new(ChartXml.A + "bodyPr", new XAttribute("spcFirstLastPara", 1), new XAttribute("vertOverflow", "ellipsis"), new XAttribute("horzOverflow", "overflow"), new XAttribute("wrap", "square"),
        new XAttribute("lIns", 0), new XAttribute("tIns", 0), new XAttribute("rIns", 0), new XAttribute("bIns", 0), new XAttribute("anchor", "ctr"), new XAttribute("anchorCtr", 1));

    /// <summary>The box that stands in place of a chart.</summary>
    public static XElement Note((long X, long Y, long Width, long Height) box, Culture culture)
    {
        var made = XElement.Parse($"<r xmlns:xdr=\"{Drawing}\" xmlns:a=\"{ChartMarkup.A}\">{Instead(box, culture)}</r>", LoadOptions.PreserveWhitespace).Elements().First();
        made.Remove();
        return made;
    }

    /// <summary>
    /// What stands on a sheet of its own in place of a chart of the newer kinds: Excel writes a chart without values there, on
    /// which the box lies that says so. A relationship of the chart's part names the drawing of the box.
    /// </summary>
    public static (XElement Frame, string Chart, string Box) Alone(string chart, string box, Culture culture)
    {
        var made = XElement.Parse($"<r xmlns:xdr=\"{Drawing}\" xmlns:a=\"{ChartMarkup.A}\"><xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"0\" name=\"\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic>"
            + $"<a:graphicData uri=\"{ChartMarkup.C}\"><c:chart xmlns:c=\"{ChartMarkup.C}\" xmlns:r=\"{Relationships}\" r:id=\"{chart}\"/></a:graphicData></a:graphic></xdr:graphicFrame></r>").Elements().First();
        made.Remove();
        string Axis(string name, string id, string other, string place, string more, string crossing) => $"<c:{name}><c:axId val=\"{id}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"0\"/><c:axPos val=\"{place}\"/>{more}"
            + $"<c:majorTickMark val=\"out\"/><c:minorTickMark val=\"none\"/><c:tickLblPos val=\"nextTo\"/><c:crossAx val=\"{other}\"/><c:crosses val=\"autoZero\"/>{crossing}</c:{name}>";
        const string Head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n";
        var margin = culture.Words.PageMargin.ToString(CultureInfo.InvariantCulture);
        var empty = $"{Head}<c:chartSpace xmlns:c=\"{ChartMarkup.C}\" xmlns:a=\"{ChartMarkup.A}\" xmlns:r=\"{Relationships}\"><c:date1904 val=\"0\"/><c:roundedCorners val=\"0\"/><c:style val=\"2\"/><c:chart><c:autoTitleDeleted val=\"0\"/><c:plotArea><c:layout/>"
            + "<c:barChart><c:barDir val=\"col\"/><c:grouping val=\"clustered\"/><c:varyColors val=\"0\"/><c:dLbls><c:showLegendKey val=\"0\"/><c:showVal val=\"0\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/></c:dLbls>"
            + $"<c:gapWidth val=\"150\"/><c:axId val=\"1\"/><c:axId val=\"2\"/></c:barChart>{Axis("catAx", "1", "2", "b", "", "<c:auto val=\"1\"/><c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/><c:noMultiLvlLbl val=\"0\"/>")}{Axis("valAx", "2", "1", "l", "<c:majorGridlines/>", "<c:crossBetween val=\"between\"/>")}</c:plotArea>"
            + "<c:legend><c:legendPos val=\"r\"/><c:overlay val=\"0\"/></c:legend><c:plotVisOnly val=\"1\"/><c:dispBlanksAs val=\"gap\"/><c:showDLblsOverMax val=\"0\"/></c:chart>"
            + $"<c:printSettings><c:headerFooter/><c:pageMargins b=\"{margin}\" l=\"0.7\" r=\"0.7\" t=\"{margin}\" header=\"0.3\" footer=\"0.3\"/><c:pageSetup/></c:printSettings><c:userShapes r:id=\"{box}\"/></c:chartSpace>";
        var note = Note((0, 0, OwnWidth, OwnHeight), culture);
        note.Descendants().First(e => e.Name.LocalName == "cNvPr").ReplaceAttributes(new XAttribute("id", "2"), new XAttribute("name", (German(culture) ? "Rechteck" : "Rectangle") + " 1"));
        var shape = note.ToString(SaveOptions.DisableFormatting).Replace("xdr:", "cdr:", StringComparison.Ordinal).Replace($" xmlns:xdr=\"{Drawing}\"", "", StringComparison.Ordinal);
        return (made, empty, $"{Head}<c:userShapes xmlns:c=\"{ChartMarkup.C}\" xmlns:a=\"{ChartMarkup.A}\"><cdr:relSizeAnchor xmlns:cdr=\"http://schemas.openxmlformats.org/drawingml/2006/chartDrawing\"><cdr:from><cdr:x>0</cdr:x><cdr:y>0</cdr:y></cdr:from>"
            + $"<cdr:to><cdr:x>1</cdr:x><cdr:y>1</cdr:y></cdr:to>{shape}</cdr:relSizeAnchor></c:userShapes>");
    }

    /// <summary>The size of a chart on a sheet of its own as files give it, in EMU: the paper decides how large it is (Letter and A4 alike, measured).</summary>
    public const long OwnWidth = 9305925, OwnHeight = 6010275;
}
