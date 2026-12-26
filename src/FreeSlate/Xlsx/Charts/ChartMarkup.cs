using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Charts;

/// <summary>What a chart takes a series from: references as a chart keeps them (Sheet1!$B$2:$B$5), without an equals sign.</summary>
sealed record SeriesSource(string Values, string? Name = null, string? Categories = null, string? Sizes = null, CategoryKind Kind = CategoryKind.Texts, int? Index = null)
{
    /// <summary>The cell that names the categories, which a map tells Excel what sort of places they are by.</summary>
    public string? CategoryName { get; init; }

    /// <summary>Whether the values are words: a map gives each its color.</summary>
    public bool Words { get; init; }
}

/// <summary>
/// Charts as Excel begins them: the chart part of each kind with the looks a new chart of Excel has (measured from the
/// charts Excel 16 makes for the kinds of its dialog, tests/corpus/xlsx/questions/make/11-charts).
/// </summary>
static class ChartMarkup
{
    public const string C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    public const string A = "http://schemas.openxmlformats.org/drawingml/2006/main";

    /// <summary>The axes of a chart name one another by numbers of the file's own.</summary>
    const string First = "111111101", Second = "111111102", Third = "111111103", SecondFirst = "111111104", SecondSecond = "111111105";

    const string NoLine = "<a:ln><a:noFill/></a:ln>";
    public const string Plain = "<a:noFill/>" + NoLine + "<a:effectLst/>";
    const string NoLabels = "<c:dLbls><c:showLegendKey val=\"0\"/><c:showVal val=\"0\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/>";

    static string Int(long value) => value.ToString(CultureInfo.InvariantCulture);

    /// <summary>The text color lightened to a share of itself: Excel's greys of a chart.</summary>
    static string Grey(int percent) => $"<a:solidFill><a:schemeClr val=\"tx1\"><a:lumMod val=\"{Int(percent * 1000)}\"/><a:lumOff val=\"{Int((100 - percent) * 1000)}\"/></a:schemeClr></a:solidFill>";

    public static string Fine(int percent) => $"<a:ln w=\"9525\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\">{Grey(percent)}<a:round/></a:ln>";

    /// <summary>The colors the series of a chart have in turn: the theme's six accents, then those darker and lighter.</summary>
    static readonly string[] Variations =
    [
        "", "<a:lumMod val=\"60000\"/>", "<a:lumMod val=\"80000\"/><a:lumOff val=\"20000\"/>", "<a:lumMod val=\"80000\"/>", "<a:lumMod val=\"60000\"/><a:lumOff val=\"40000\"/>",
        "<a:lumMod val=\"50000\"/>", "<a:lumMod val=\"70000\"/><a:lumOff val=\"30000\"/>", "<a:lumMod val=\"70000\"/>", "<a:lumMod val=\"50000\"/><a:lumOff val=\"50000\"/>",
    ];

    public static string Accent(int index, string more = "")
    {
        var inside = Variations[index / 6 % Variations.Length] + more;
        return $"<a:solidFill><a:schemeClr val=\"accent{Int(index % 6 + 1)}\"{(inside.Length > 0 ? $">{inside}</a:schemeClr>" : "/>")}</a:solidFill>";
    }

    /// <summary>How the texts of a chart look: grey, in the theme's body font.</summary>
    public static string Texts(int size, bool title, string rotation = "0") =>
        $"<c:txPr><a:bodyPr rot=\"{rotation}\" spcFirstLastPara=\"1\" vertOverflow=\"ellipsis\" vert=\"horz\" wrap=\"square\" anchor=\"ctr\" anchorCtr=\"1\"/><a:lstStyle/><a:p><a:pPr>{TextLook(size, title)}</a:pPr><a:endParaRPr lang=\"en-US\"/></a:p></c:txPr>";

    public static string TextLook(int size, bool title) =>
        $"<a:defRPr sz=\"{Int(size)}\" b=\"0\" i=\"0\" u=\"none\" strike=\"noStrike\" kern=\"1200\"{(title ? " spc=\"0\"" : "")} baseline=\"0\">{Grey(65)}<a:latin typeface=\"+mn-lt\"/><a:ea typeface=\"+mn-ea\"/><a:cs typeface=\"+mn-cs\"/></a:defRPr>";

    public static string Properties(string inside) => $"<c:spPr>{inside}</c:spPr>";

    /// <summary>A title that shows the only series' name, or a word for a title, until it is given a text.</summary>
    public static string Title(int size = 1400) => $"<c:title><c:overlay val=\"0\"/>{Properties(Plain)}{Texts(size, true)}</c:title>";

    /// <summary>An axis' title, as Excel begins it: upright beside a value axis at the side.</summary>
    public static string AxisTitle(string text, bool upright) =>
        $"<c:title><c:tx><c:rich><a:bodyPr rot=\"{(upright ? "-5400000" : "0")}\" spcFirstLastPara=\"1\" vertOverflow=\"ellipsis\" vert=\"horz\" wrap=\"square\" anchor=\"ctr\" anchorCtr=\"1\"/><a:lstStyle/>"
        + $"<a:p><a:pPr>{TextLook(1000, false)}</a:pPr><a:r><a:rPr lang=\"en-US\"/><a:t>{Escape(text)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val=\"0\"/>{Properties(Plain)}{Texts(1000, false, upright ? "-5400000" : "0")}</c:title>";

    /// <summary>The unit an axis counts in, written beside it: as its title.</summary>
    public static string UnitLabel(bool upright) =>
        $"<c:dispUnitsLbl>{Properties(Plain)}{Texts(1000, false, upright ? "-5400000" : "0")}</c:dispUnitsLbl>";

    public static string Legend(string position) => $"<c:legend><c:legendPos val=\"{position}\"/><c:overlay val=\"0\"/>{Properties(Plain)}{Texts(900, false)}</c:legend>";

    public static string Gridlines(string name, int percent) => $"<c:{name}>{Properties(Fine(percent) + "<a:effectLst/>")}</c:{name}>";

    public static string Escape(string text) => System.Security.SecurityElement.Escape(text) ?? "";

    public static XElement Parse(string markup)
    {
        // Taken out of what it was read in: an element with a parent is copied where it is put, and changes to it are lost.
        var made = XElement.Parse($"<r xmlns:c=\"{C}\" xmlns:a=\"{A}\">{markup}</r>", LoadOptions.PreserveWhitespace).Elements().First();
        made.Remove();
        return made;
    }

    /// <summary>
    /// Takes the looks new charts have since 2013 from markup: what is left is drawn by the chart's style and the theme alone, as the charts are that Excel's older commands make for macros
    /// (ChartObjects.Add, measured: vbaexcel3/11 and 12).
    /// </summary>
    public static XElement Plainly(XElement made)
    {
        XNamespace c = C, a = A;
        foreach (var looks in made.DescendantsAndSelf().Where(e => e.Name == c + "spPr" || e.Name == c + "txPr").ToList())
        {
            // Labels say all the same that they have no fill and no line, and how much room is around their letters (measured).
            if (looks.Parent?.Name == c + "dLbls")
            {
                if (looks.Element(a + "bodyPr") is { } box)
                    box.Attributes().Where(t => t.Name.LocalName is "rot" or "spcFirstLastPara" or "vertOverflow" or "vert" or "anchorCtr").Remove();
            }
            // Points without a line between them say so.
            else if (looks.Parent is { } holder && holder.Name == c + "ser" && looks.Elements().First() is var first && first.Name == a + "ln" && first.Element(a + "noFill") != null)
                looks.ReplaceWith(new XElement(c + "spPr", new XElement(a + "ln", new XAttribute("w", "28575"), new XElement(a + "noFill"))));
            else if (looks != made)
                looks.Remove();
        }
        foreach (var letters in made.Descendants(a + "defRPr"))
            letters.RemoveAll();
        foreach (var piece in made.DescendantsAndSelf().Where(e => e.Name.Namespace == c).ToList())
        {
            switch (piece.Name.LocalName)
            {
                case "bandFmts":
                case "dPt" when !piece.Elements().Any(e => e.Name.LocalName is "explosion"):
                case "marker" when piece.Element(c + "symbol")?.Attribute("val")?.Value is "circle":
                    if (piece != made)
                        piece.Remove();
                    break;
            }
        }
        return Barely(made);
    }

    /// <summary>
    /// Gives a chart, or a piece of one, the settings of charts no style has set: marks outside the axes, more room between columns and less in rings. So begin the charts of Excel's older commands, those that get
    /// another kind, and new ones of a style that is not the usual one of their kind (measured).
    /// </summary>
    public static XElement Barely(XElement made)
    {
        XNamespace c = C;
        foreach (var piece in made.DescendantsAndSelf().Where(e => e.Name.Namespace == c).ToList())
        {
            switch (piece.Name.LocalName)
            {
                case "majorTickMark" when piece.Parent?.Name.LocalName is "catAx" or "valAx" or "dateAx" or "serAx":
                    piece.SetAttributeValue("val", "out");
                    break;
                case "gapWidth" when piece.Parent?.Name.LocalName is "barChart" or "ofPieChart":
                    piece.SetAttributeValue("val", "150");
                    break;
                case "overlap" when piece.Attribute("val")?.Value == "-27":
                    piece.Remove();
                    break;
                case "holeSize":
                    piece.SetAttributeValue("val", "50");
                    break;
                // Charts in depth are seen in perspective, and round ones a little flatter.
                case "rAngAx":
                    piece.SetAttributeValue("val", "0");
                    break;
                case "rotX" when piece.Attribute("val")?.Value == "30":
                    piece.SetAttributeValue("val", "15");
                    break;
                // Between points the lines run across alone, and what is seen from above tells no heights.
                case "majorGridlines" when piece.Parent is { } axis && axis.Name == c + "valAx" && axis.Element(c + "axPos")?.Attribute("val")?.Value is "b" or "t" && axis.Parent?.Elements().Any(e => e.Name.LocalName is "scatterChart" or "bubbleChart") == true:
                    piece.Remove();
                    break;
                case "tickLblPos" when piece.Parent is { } heights && heights.Name == c + "valAx" && heights.Parent?.Element(c + "surfaceChart") != null:
                    piece.SetAttributeValue("val", "none");
                    break;
            }
        }
        return made;
    }

    /// <summary>Whether a kind plots pairs of numbers rather than values by categories.</summary>
    public static bool IsScatter(ChartKind kind) => kind is >= ChartKind.Scatter and <= ChartKind.Bubble3D;

    public static bool IsPie(ChartKind kind) => kind is >= ChartKind.Pie and <= ChartKind.DoughnutExploded;

    public static bool IsStock(ChartKind kind) => kind is >= ChartKind.StockHighLowClose and <= ChartKind.StockVolumeOpenHighLowClose;

    public static bool Is3D(ChartKind kind) => kind is ChartKind.Column3D or ChartKind.Column3DStacked or ChartKind.Column3DPercent or ChartKind.Column3DDeep or ChartKind.Bar3D or ChartKind.Bar3DStacked or ChartKind.Bar3DPercent
        or ChartKind.Line3D or ChartKind.Area3D or ChartKind.Area3DStacked or ChartKind.Area3DPercent or ChartKind.Pie3D or ChartKind.Pie3DExploded or >= ChartKind.Surface and <= ChartKind.ContourWireframe;

    /// <summary>The style new charts have, for programs that know the 48 of 2010 and for those that know only the first ones.</summary>
    static string Style(int number) => "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice Requires=\"c14\" xmlns:c14=\"http://schemas.microsoft.com/office/drawing/2007/8/2/chart\">"
        + $"<c14:style val=\"{Int(number + 100)}\"/></mc:Choice><mc:Fallback><c:style val=\"{Int(number)}\"/></mc:Fallback></mc:AlternateContent>";

    /// <summary>The number of a style of 2007, as a chart says it.</summary>
    public static XElement StyleOf(int number) => Parse(Style(number));

    /// <summary>The whole chart part of a new chart.</summary>
    public static XDocument Chart(ChartKind kind, ChartSource source)
    {
        var series = source.Series;
        var text = new StringBuilder($"<c:chartSpace xmlns:c=\"{C}\" xmlns:a=\"{A}\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">")
            .Append("<c:date1904 val=\"0\"/><c:roundedCorners val=\"0\"/>").Append(Style(2)).Append("<c:chart>").Append(Title(kind is ChartKind.PieOfPie or ChartKind.BarOfPie ? 1440 : 1400)).Append("<c:autoTitleDeleted val=\"0\"/>")
            .Append(View(kind)).Append(PlotArea(kind, source));
        if (series.Count > 1 || IsPie(kind))
            text.Append(Legend(kind is >= ChartKind.Radar and <= ChartKind.RadarFilled ? "t" : "b"));
        text.Append("<c:plotVisOnly val=\"1\"/><c:dispBlanksAs val=\"").Append(Blanks(kind)).Append("\"/><c:showDLblsOverMax val=\"0\"/></c:chart>")
            .Append(Properties("<a:solidFill><a:schemeClr val=\"bg1\"/></a:solidFill>" + Fine(15) + "<a:effectLst/>"))
            .Append("<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr/></a:pPr><a:endParaRPr lang=\"en-US\"/></a:p></c:txPr></c:chartSpace>");
        return XDocument.Parse(text.ToString(), LoadOptions.PreserveWhitespace);
    }

    /// <summary>What a kind draws for an empty cell to begin with: stacked lines and areas fall to zero there.</summary>
    static string Blanks(ChartKind kind) => kind is ChartKind.LineStacked or ChartKind.LinePercent or ChartKind.LineMarkersStacked or ChartKind.LineMarkersPercent
        or >= ChartKind.Area and <= ChartKind.Area3DPercent or >= ChartKind.Surface and <= ChartKind.ContourWireframe ? "zero" : "gap";

    /// <summary>How a chart in three dimensions is seen, with its walls and floor; nothing for others.</summary>
    public static string View(ChartKind kind)
    {
        if (!Is3D(kind))
            return "";
        var view = kind switch
        {
            ChartKind.Pie3D or ChartKind.Pie3DExploded => "<c:rotX val=\"30\"/><c:rotY val=\"0\"/><c:depthPercent val=\"100\"/><c:rAngAx val=\"0\"/>",
            ChartKind.Line3D or ChartKind.Surface or ChartKind.SurfaceWireframe => "<c:rotX val=\"15\"/><c:rotY val=\"20\"/><c:rAngAx val=\"0\"/>",
            ChartKind.Contour or ChartKind.ContourWireframe => "<c:rotX val=\"90\"/><c:rotY val=\"0\"/><c:rAngAx val=\"0\"/><c:perspective val=\"0\"/>",
            ChartKind.Area3D or ChartKind.Area3DStacked or ChartKind.Area3DPercent => "<c:rotX val=\"15\"/><c:rotY val=\"20\"/><c:depthPercent val=\"100\"/><c:rAngAx val=\"0\"/>",
            _ => "<c:rotX val=\"15\"/><c:rotY val=\"20\"/><c:depthPercent val=\"100\"/><c:rAngAx val=\"1\"/>",
        };
        var wall = "<c:thickness val=\"0\"/>" + Properties(Plain + "<a:sp3d/>");
        var floor = kind is ChartKind.Area3D or ChartKind.Area3DStacked or ChartKind.Area3DPercent
            ? "<c:thickness val=\"0\"/>" + Properties($"<a:noFill/>{Fine(15)}<a:effectLst/><a:sp3d contourW=\"9525\"><a:contourClr>{Grey(15).Replace("<a:solidFill>", "", StringComparison.Ordinal).Replace("</a:solidFill>", "", StringComparison.Ordinal)}</a:contourClr></a:sp3d>")
            : wall;
        return $"<c:view3D>{view}</c:view3D><c:floor>{floor}</c:floor><c:sideWall>{wall}</c:sideWall><c:backWall>{wall}</c:backWall>";
    }

    /// <summary>The plot area: the series in the groups of the kind, and the axes.</summary>
    public static string PlotArea(ChartKind kind, ChartSource source)
    {
        // The rays of a radar are words even where dates name them.
        var (series, points, categoryFormat, valueFormat, dates) = (source.Series, source.Points, source.CategoryFormat, source.ValueFormat, source.Dates && kind is not (>= ChartKind.Radar and <= ChartKind.RadarFilled));
        var text = new StringBuilder("<c:plotArea><c:layout/>");
        var volume = kind is ChartKind.StockVolumeHighLowClose or ChartKind.StockVolumeOpenHighLowClose;
        if (volume)
        {
            text.Append(Group(ChartKind.Column, [Series(ChartKind.Column, series[0], 0, points, "<a:ln w=\"19050\"><a:noFill/></a:ln>")], First, Second, volume: true));
            text.Append(Group(kind, [.. series.Skip(1).Select((s, i) => Series(kind, s, i + 1, points, last: i == series.Count - 2))], SecondFirst, SecondSecond));
        }
        else
            text.Append(Group(kind, [.. series.Select((s, i) => Series(kind, s, i, points, last: i == series.Count - 1))], First, Second));
        if (!IsPie(kind))
            text.Append(Axes(kind, categoryFormat, valueFormat, dates));
        if (volume)
            text.Append(ValueAxis(kind, SecondSecond, SecondFirst, "r", valueFormat, "between", crosses: "max")).Append(CategoryAxis(kind, SecondFirst, SecondSecond, "b", categoryFormat, dates, deleted: true));
        return text.Append(Properties(Plain)).Append("</c:plotArea>").ToString();
    }

    /// <summary>The two or three axes of a kind of chart.</summary>
    static string Axes(ChartKind kind, string? categoryFormat, string? valueFormat, bool dates)
    {
        if (IsScatter(kind))
            return ValueAxis(kind, First, Second, "b", categoryFormat, "midCat") + ValueAxis(kind, Second, First, "l", valueFormat, "midCat");
        var bars = kind is >= ChartKind.Bar and <= ChartKind.Bar3DPercent;
        var percent = kind is ChartKind.ColumnPercent or ChartKind.Column3DPercent or ChartKind.BarPercent or ChartKind.Bar3DPercent or ChartKind.LinePercent or ChartKind.LineMarkersPercent or ChartKind.AreaPercent or ChartKind.Area3DPercent;
        var middle = kind is >= ChartKind.Area and <= ChartKind.Area3DPercent or >= ChartKind.Surface and <= ChartKind.ContourWireframe;
        return CategoryAxis(kind, First, Second, bars ? "l" : "b", categoryFormat, dates) + ValueAxis(kind, Second, First, bars ? "b" : "l", percent ? "0%" : valueFormat, middle ? "midCat" : "between")
            + (Deep(kind) ? $"<c:serAx>{Begin(Third, "b")}{Ticks(Marked(kind))}{Properties(Marked(kind) ? $"<a:noFill/>{Fine(15)}<a:effectLst/>" : Plain)}{Texts(900, false, "-60000000")}<c:crossAx val=\"{Second}\"/><c:crosses val=\"autoZero\"/></c:serAx>" : "");
    }

    /// <summary>Whether the series stand behind one another, along an axis of their own.</summary>
    static bool Deep(ChartKind kind) => kind is ChartKind.Column3DDeep or ChartKind.Line3D or ChartKind.Area3D or >= ChartKind.Surface and <= ChartKind.ContourWireframe;

    /// <summary>Whether the category axis has marks at its units, as areas and the lines and surfaces in space have.</summary>
    static bool Marked(ChartKind kind) => kind is ChartKind.Line3D or >= ChartKind.Area and <= ChartKind.Area3DPercent or >= ChartKind.Surface and <= ChartKind.ContourWireframe;

    static string Begin(string id, string side, bool deleted = false) =>
        $"<c:axId val=\"{id}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"{(deleted ? "1" : "0")}\"/><c:axPos val=\"{side}\"/>";

    static string Ticks(bool marked, string labels = "nextTo") => $"<c:majorTickMark val=\"{(marked ? "out" : "none")}\"/><c:minorTickMark val=\"none\"/><c:tickLblPos val=\"{labels}\"/>";

    public static string CategoryAxis(ChartKind kind, string id, string other, string side, string? format, bool dates, bool deleted = false)
    {
        var flat = Is3D(kind) && !Marked(kind);
        var look = deleted ? "" : Properties(flat ? Plain : $"<a:noFill/>{Fine(15)}<a:effectLst/>") + Texts(900, false, "-60000000");
        var name = dates ? "dateAx" : "catAx";
        return $"<c:{name}>{Begin(id, side, deleted)}{(format != null ? $"<c:numFmt formatCode=\"{Escape(format)}\" sourceLinked=\"1\"/>" : "")}{Ticks(Marked(kind) || dates || deleted && !IsStock(kind))}{look}<c:crossAx val=\"{other}\"/>{(deleted ? "" : "<c:crosses val=\"autoZero\"/>")}<c:auto val=\"1\"/>"
            + (dates ? "<c:lblOffset val=\"100\"/><c:baseTimeUnit val=\"days\"/>" : "<c:lblAlgn val=\"ctr\"/><c:lblOffset val=\"100\"/><c:noMultiLvlLbl val=\"0\"/>") + $"</c:{name}>";
    }

    public static string ValueAxis(ChartKind kind, string id, string other, string side, string? format, string between, string crosses = "autoZero", bool gridlines = true)
    {
        var scatter = IsScatter(kind);
        var hidden = kind is ChartKind.Contour or ChartKind.ContourWireframe;
        return $"<c:valAx>{Begin(id, side)}{(gridlines ? Gridlines("majorGridlines", 15) : "")}{(format != null ? $"<c:numFmt formatCode=\"{Escape(format)}\" sourceLinked=\"1\"/>" : "")}{Ticks(false, hidden ? "none" : "nextTo")}"
            + $"{Properties(scatter ? $"<a:noFill/>{Fine(25)}<a:effectLst/>" : Plain)}{Texts(900, false, "-60000000")}<c:crossAx val=\"{other}\"/><c:crosses val=\"{crosses}\"/><c:crossBetween val=\"{between}\"/></c:valAx>";
    }

    /// <summary>The element a kind's series stand in, with what it says of them all.</summary>
    /// <param name="volume">The columns of a volume beneath a stock chart, which have the plain distance.</param>
    public static string Group(ChartKind kind, IReadOnlyList<string> series, string first, string second, bool volume = false)
    {
        var all = string.Concat(series);
        var axes = $"<c:axId val=\"{first}\"/><c:axId val=\"{second}\"/>";
        var labels = NoLabels + (IsPie(kind) ? "<c:showLeaderLines val=\"1\"/>" : "") + "</c:dLbls>";
        var stacking = kind.ToString() is var name && name.Contains("Percent", StringComparison.Ordinal) ? "percentStacked" : name.Contains("Stacked", StringComparison.Ordinal) ? "stacked" : "standard";
        switch (kind)
        {
            case <= ChartKind.Bar3DPercent:
                var side = kind >= ChartKind.Bar ? "bar" : "col";
                var grouping = stacking == "standard" && kind != ChartKind.Column3DDeep ? "clustered" : stacking;
                return Is3D(kind)
                    ? $"<c:bar3DChart><c:barDir val=\"{side}\"/><c:grouping val=\"{grouping}\"/><c:varyColors val=\"0\"/>{all}{labels}<c:gapWidth val=\"150\"/><c:shape val=\"box\"/>{axes}<c:axId val=\"{(Deep(kind) ? Third : "0")}\"/></c:bar3DChart>"
                    : $"<c:barChart><c:barDir val=\"{side}\"/><c:grouping val=\"{grouping}\"/><c:varyColors val=\"0\"/>{all}{labels}<c:gapWidth val=\"{(stacking != "standard" || volume ? "150" : kind == ChartKind.Bar ? "182" : "219")}\"/>"
                      + (volume || kind == ChartKind.Bar ? "" : $"<c:overlap val=\"{(stacking != "standard" ? "100" : "-27")}\"/>") + $"{axes}</c:barChart>";
            case ChartKind.Line3D:
                return $"<c:line3DChart><c:grouping val=\"standard\"/><c:varyColors val=\"0\"/>{all}{labels}{axes}<c:axId val=\"{Third}\"/></c:line3DChart>";
            case <= ChartKind.LineMarkersPercent:
                return $"<c:lineChart><c:grouping val=\"{stacking}\"/><c:varyColors val=\"0\"/>{all}{labels}{(kind >= ChartKind.LineMarkers ? "<c:marker val=\"1\"/>" : "")}<c:smooth val=\"0\"/>{axes}</c:lineChart>";
            case <= ChartKind.AreaPercent:
                return $"<c:areaChart><c:grouping val=\"{stacking}\"/><c:varyColors val=\"0\"/>{all}{labels}{axes}</c:areaChart>";
            case <= ChartKind.Area3DPercent:
                return $"<c:area3DChart><c:grouping val=\"{stacking}\"/><c:varyColors val=\"0\"/>{all}{labels}{axes}<c:axId val=\"{(Deep(kind) ? Third : "0")}\"/></c:area3DChart>";
            case ChartKind.Pie or ChartKind.PieExploded:
                return $"<c:pieChart><c:varyColors val=\"1\"/>{all}{labels}<c:firstSliceAng val=\"0\"/></c:pieChart>";
            case ChartKind.Pie3D or ChartKind.Pie3DExploded:
                return $"<c:pie3DChart><c:varyColors val=\"1\"/>{all}{labels}</c:pie3DChart>";
            case ChartKind.PieOfPie or ChartKind.BarOfPie:
                return $"<c:ofPieChart><c:ofPieType val=\"{(kind == ChartKind.PieOfPie ? "pie" : "bar")}\"/><c:varyColors val=\"1\"/>{all}{labels}<c:gapWidth val=\"100\"/><c:secondPieSize val=\"75\"/>{Gridlines("serLines", 35)}</c:ofPieChart>";
            case ChartKind.Doughnut or ChartKind.DoughnutExploded:
                return $"<c:doughnutChart><c:varyColors val=\"1\"/>{all}{labels}<c:firstSliceAng val=\"0\"/><c:holeSize val=\"75\"/></c:doughnutChart>";
            case <= ChartKind.ScatterLinesMarkers:
                return $"<c:scatterChart><c:scatterStyle val=\"{(kind is ChartKind.ScatterSmooth or ChartKind.ScatterSmoothMarkers ? "smoothMarker" : "lineMarker")}\"/><c:varyColors val=\"0\"/>{all}{labels}{axes}</c:scatterChart>";
            case <= ChartKind.Bubble3D:
                return $"<c:bubbleChart><c:varyColors val=\"0\"/>{all}{labels}<c:bubbleScale val=\"100\"/><c:showNegBubbles val=\"0\"/>{axes}</c:bubbleChart>";
            case <= ChartKind.RadarFilled:
                return $"<c:radarChart><c:radarStyle val=\"{(kind == ChartKind.RadarFilled ? "filled" : "marker")}\"/><c:varyColors val=\"0\"/>{all}{labels}{axes}</c:radarChart>";
            case <= ChartKind.StockVolumeOpenHighLowClose:
                var bars = kind is ChartKind.StockOpenHighLowClose or ChartKind.StockVolumeOpenHighLowClose ? UpDownBars(150) : "";
                return $"<c:stockChart>{all}{labels}{Gridlines("hiLowLines", 75)}{bars}{axes}</c:stockChart>";
            default:
                var element = kind is ChartKind.Contour or ChartKind.ContourWireframe ? "surfaceChart" : "surface3DChart";
                var wires = kind is ChartKind.SurfaceWireframe or ChartKind.ContourWireframe;
                var bands = string.Concat(Enumerable.Range(0, 15).Select(i => $"<c:bandFmt><c:idx val=\"{Int(i)}\"/>{Properties(Band(i, wires))}</c:bandFmt>"));
                return $"<c:{element}><c:wireframe val=\"{(wires ? "1" : "0")}\"/>{all}<c:bandFmts>{bands}</c:bandFmts>{axes}<c:axId val=\"{Third}\"/></c:{element}>";
        }
    }

    static string Around(int percent) => $"<a:ln w=\"9525\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\">{Grey(percent)}<a:round/></a:ln>";

    static string Band(int index, bool wires) => wires ? $"<a:ln w=\"9525\" cap=\"rnd\">{Accent(index)}<a:round/></a:ln><a:effectLst/>" : $"{Accent(index)}<a:ln/><a:effectLst/><a:sp3d/>";

    public const string PartType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
    public const string PartContent = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";

    /// <summary>
    /// Puts the part of a new chart into the package, and beside it those of its style and its colors: from them Excel takes the looks of what is added to the chart later. The relationship by which the drawing
    /// names it.
    /// </summary>
    public static string Add(Workbook book, string drawing, ChartKind kind, XDocument document)
    {
        var part = Editing.SheetParts.Free(book.Package, "/xl/charts/chart", ".xml");
        var relationship = Editing.SheetParts.Add(book.Package, drawing, part, PackageParts.Bytes(document), PartType, PartContent);
        Looks.LookPart.Give(book, part, Looks.LookTable.Usual(kind), Looks.LookColors.Usual);
        return relationship;
    }

    /// <summary>Refuses series a kind of chart cannot be made of: a stock chart shows a fixed number of prices, a surface lies between series.</summary>
    public static void Check(ChartKind kind, int series)
    {
        var needed = kind switch { ChartKind.StockHighLowClose => 3, ChartKind.StockOpenHighLowClose or ChartKind.StockVolumeHighLowClose => 4, ChartKind.StockVolumeOpenHighLowClose => 5, _ => 0 };
        if (needed > 0 && series != needed)
            throw new InvalidOperationException($"To create this stock chart, arrange the data in {needed} series in the order of its name.");
        if (kind is >= ChartKind.Surface and <= ChartKind.ContourWireframe && series < 2)
            throw new InvalidOperationException("A surface chart must have at least two series.");
        if (series == 0 && ExtendedMarkup.Is(kind))
            throw new InvalidOperationException("The cells hold no values to plot.");
        // Measured with columns, lines and boxes: 255 columns of cells are drawn, 256 refused.
        if (series > MostSeries)
            throw new InvalidOperationException("The maximum number of data series per chart is 255.");
    }

    public const int MostSeries = 255;

    /// <summary>The categories of a series, or the x values of points.</summary>
    public static string Categories(string name, SeriesSource source) => source.Categories == null ? ""
        : source.Kind == CategoryKind.Levels ? $"<c:{name}><c:multiLvlStrRef><c:f>{Escape(source.Categories)}</c:f></c:multiLvlStrRef></c:{name}>" : Reference(name, source.Categories, source.Kind == CategoryKind.Texts);

    public static string Reference(string name, string? formula, bool texts) => formula == null ? "" : texts ? $"<c:{name}><c:strRef><c:f>{Escape(formula)}</c:f></c:strRef></c:{name}>" : $"<c:{name}><c:numRef><c:f>{Escape(formula)}</c:f></c:numRef></c:{name}>";

    /// <summary>A series of a kind of chart with the color of its place.</summary>
    /// <param name="last">The last series of a stock chart is the one whose points show: the closing price.</param>
    public static string Series(ChartKind kind, SeriesSource source, int index, int points, string? line = null, bool last = false)
    {
        // A series keeps its number, which gives it its color, wherever it stands in the order.
        var order = index;
        index = source.Index ?? index;
        var head = $"<c:ser><c:idx val=\"{Int(index)}\"/><c:order val=\"{Int(order)}\"/>{Reference("tx", source.Name, true)}";
        var data = Categories("cat", source) + Reference("val", source.Values, false);
        var pairs = Categories("xVal", source) + Reference("yVal", source.Values, false);
        const string Invert = "<c:invertIfNegative val=\"0\"/>", End = "</c:ser>", NoMarker = "<c:marker><c:symbol val=\"none\"/></c:marker>";
        string Thick(int width) => $"<a:ln w=\"{Int(width)}\" cap=\"rnd\">{Accent(index)}<a:round/></a:ln><a:effectLst/>";
        string Marker(string symbol = "circle", int size = 5) => $"<c:marker><c:symbol val=\"{symbol}\"/><c:size val=\"{Int(size)}\"/>{MarkerLook(index)}</c:marker>";
        var filled = Properties($"{Accent(index)}{line ?? NoLine}<a:effectLst/>{(Is3D(kind) ? "<a:sp3d/>" : "")}");
        switch (kind)
        {
            case <= ChartKind.Bar3DPercent:
                return head + filled + Invert + data + End;
            case ChartKind.Line3D:
                return head + filled + data + "<c:smooth val=\"0\"/>" + End;
            case <= ChartKind.LineMarkersPercent:
                return head + Properties(Thick(28575)) + (kind >= ChartKind.LineMarkers ? Marker() : NoMarker) + data + "<c:smooth val=\"0\"/>" + End;
            case <= ChartKind.Area3DPercent or ChartKind.RadarFilled:
                return head + filled + data + End;
            case <= ChartKind.DoughnutExploded:
                // The slice that stands for the second pie has a color of its own.
                var slices = points + (kind is ChartKind.PieOfPie or ChartKind.BarOfPie ? 1 : 0);
                var solid = kind is ChartKind.Pie3D or ChartKind.Pie3DExploded;
                return head + (kind is ChartKind.PieExploded or ChartKind.Pie3DExploded or ChartKind.DoughnutExploded ? "<c:explosion val=\"25\"/>" : "") + string.Concat(Enumerable.Range(0, slices).Select(i =>
                    $"<c:dPt><c:idx val=\"{Int(i)}\"/><c:bubble3D val=\"0\"/>{Properties(Slice(i, solid))}</c:dPt>")) + data + End;
            case <= ChartKind.ScatterLinesMarkers:
                var smooth = kind is ChartKind.ScatterSmooth or ChartKind.ScatterSmoothMarkers;
                return head + Properties(kind == ChartKind.Scatter ? "<a:ln w=\"19050\" cap=\"rnd\"><a:noFill/><a:round/></a:ln><a:effectLst/>" : Thick(19050))
                    + (kind is ChartKind.ScatterSmooth or ChartKind.ScatterLines ? NoMarker : Marker()) + pairs + $"<c:smooth val=\"{(smooth ? "1" : "0")}\"/>" + End;
            case <= ChartKind.Bubble3D:
                return head + Properties($"{Accent(index, "<a:alpha val=\"75000\"/>")}{(order > 0 ? "<a:ln w=\"25400\"><a:noFill/></a:ln>" : NoLine)}<a:effectLst/>") + Invert + pairs + Reference("bubbleSize", source.Sizes, false) + $"<c:bubble3D val=\"{(kind == ChartKind.Bubble3D ? "1" : "0")}\"/>" + End;
            case <= ChartKind.RadarMarkers:
                return head + Properties(Thick(28575)) + (kind == ChartKind.RadarMarkers ? Marker() : NoMarker) + data + End;
            case <= ChartKind.StockVolumeOpenHighLowClose:
                // The closing price shows as a dot where no bars show it.
                var dot = last && kind is ChartKind.StockHighLowClose or ChartKind.StockVolumeHighLowClose && last;
                return head + Properties("<a:ln w=\"19050\" cap=\"rnd\"><a:noFill/><a:round/></a:ln><a:effectLst/>") + (dot ? Marker("dot", kind == ChartKind.StockHighLowClose ? 3 : 5) : NoMarker) + data + "<c:smooth val=\"0\"/>" + End;
            default:
                return head + Properties(Band(index, kind is ChartKind.SurfaceWireframe or ChartKind.ContourWireframe)) + data + End;
        }
    }

    /// <summary>The look of a new series' markers: its color inside and around.</summary>
    public static string MarkerLook(int index) => Properties($"{Accent(index)}<a:ln w=\"9525\">{Accent(index)}</a:ln><a:effectLst/>");

    /// <summary>The labels of a series' points as Excel begins them.</summary>
    public static string Labels => $"<c:dLbls>{Properties(Plain)}<c:txPr><a:bodyPr rot=\"0\" spcFirstLastPara=\"1\" vertOverflow=\"ellipsis\" vert=\"horz\" wrap=\"square\" lIns=\"38100\" tIns=\"19050\" rIns=\"38100\" bIns=\"19050\" anchor=\"ctr\" anchorCtr=\"1\"><a:spAutoFit/></a:bodyPr>"
        + $"<a:lstStyle/><a:p><a:pPr>{TextLook(900, false).Replace(Grey(65), Grey(75), StringComparison.Ordinal)}</a:pPr><a:endParaRPr lang=\"en-US\"/></a:p></c:txPr><c:showLegendKey val=\"0\"/><c:showVal val=\"1\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/><c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/><c:showLeaderLines val=\"0\"/></c:dLbls>";

    static string Number(double value) => value.ToString("R", CultureInfo.InvariantCulture);

    /// <summary>A trend line in dots of its series' color.</summary>
    public static string Trend(Trendline line, string kind, int index)
    {
        var text = new StringBuilder("<c:trendline>");
        if (line.Name is { Length: > 0 } name)
            text.Append($"<c:name>{Escape(name)}</c:name>");
        text.Append(Properties($"<a:ln w=\"19050\" cap=\"rnd\">{Accent(index)}<a:prstDash val=\"sysDot\"/></a:ln><a:effectLst/>")).Append($"<c:trendlineType val=\"{kind}\"/>");
        if (line.Kind is TrendlineKind.Polynomial or TrendlineKind.MovingAverage)
            text.Append($"<c:{(line.Kind == TrendlineKind.Polynomial ? "order" : "period")} val=\"{Int(line.Order)}\"/>");
        if (line.Forward != 0)
            text.Append($"<c:forward val=\"{Number(line.Forward)}\"/>");
        if (line.Backward != 0)
            text.Append($"<c:backward val=\"{Number(line.Backward)}\"/>");
        if (line.Intercept is { } crossing)
            text.Append($"<c:intercept val=\"{Number(crossing)}\"/>");
        text.Append($"<c:dispRSqr val=\"{(line.ShowRSquared ? "1" : "0")}\"/><c:dispEq val=\"{(line.ShowEquation ? "1" : "0")}\"/>");
        if (line.ShowRSquared || line.ShowEquation)
            text.Append($"<c:trendlineLbl><c:numFmt formatCode=\"General\" sourceLinked=\"0\"/>{Properties(Plain)}{Texts(900, false)}</c:trendlineLbl>");
        return text.Append("</c:trendline>").ToString();
    }

    /// <param name="direction">Whether the bars say that they go along the values: those of columns do so of themselves.</param>
    /// <param name="across">Whether the bars go along the x values.</param>
    /// <param name="own">The amounts of each point, where those are given.</param>
    public static string Errors(ErrorBars bars, string amount, bool direction, bool across = false, string own = "") =>
        $"<c:errBars>{(direction ? $"<c:errDir val=\"{(across ? "x" : "y")}\"/>" : "")}<c:errBarType val=\"{(bars.Plus ? bars.Minus ? "both" : "plus" : "minus")}\"/><c:errValType val=\"{amount}\"/><c:noEndCap val=\"{(bars.Cap ? "0" : "1")}\"/>{own}"
        + $"{(bars.Amount is ErrorAmount.StandardError or ErrorAmount.Custom ? "" : $"<c:val val=\"{Number(bars.Value)}\"/>")}{Properties($"<a:noFill/>{Fine(65)}<a:effectLst/>")}</c:errBars>";

    /// <summary>The bars between the first and the last line of a chart: light ones up, dark ones down.</summary>
    public static string UpDownBars(int gap) =>
        $"<c:upDownBars><c:gapWidth val=\"{Int(gap)}\"/><c:upBars>{Properties($"<a:solidFill><a:schemeClr val=\"lt1\"/></a:solidFill>{Around(65)}<a:effectLst/>")}</c:upBars>"
        + $"<c:downBars>{Properties($"<a:solidFill><a:schemeClr val=\"dk1\"><a:lumMod val=\"75000\"/><a:lumOff val=\"25000\"/></a:schemeClr></a:solidFill>{Around(65)}<a:effectLst/>")}</c:downBars></c:upDownBars>";

    /// <summary>The bars a chart of lines gets when it is to have some: thinner in their lines than those of a new stock chart.</summary>
    public static string BarsBetween =>
        $"<c:upDownBars><c:gapWidth val=\"150\"/><c:upBars>{Properties($"<a:solidFill><a:schemeClr val=\"lt1\"/></a:solidFill><a:ln w=\"9525\">{Grey(15)}</a:ln><a:effectLst/>")}</c:upBars>"
        + $"<c:downBars>{Properties($"{Grey(65).Replace("tx1", "dk1", StringComparison.Ordinal)}<a:ln w=\"9525\">{Grey(65)}</a:ln><a:effectLst/>")}</c:downBars></c:upDownBars>";

    /// <summary>The table of its values a chart begins with.</summary>
    public static string Table =>
        $"<c:dTable><c:showHorzBorder val=\"1\"/><c:showVertBorder val=\"1\"/><c:showOutline val=\"1\"/><c:showKeys val=\"1\"/>{Properties($"<a:noFill/>{Fine(15)}<a:effectLst/>")}{Texts(900, false)}</c:dTable>";

    /// <summary>A slice of a pie: the color of its place, parted from the next by a line of the background's color.</summary>
    public static string Slice(int index, bool solid) => solid
        ? $"{Accent(index)}<a:ln w=\"25400\"><a:solidFill><a:schemeClr val=\"lt1\"/></a:solidFill></a:ln><a:effectLst/><a:sp3d contourW=\"25400\"><a:contourClr><a:schemeClr val=\"lt1\"/></a:contourClr></a:sp3d>"
        : $"{Accent(index)}<a:ln w=\"19050\"><a:solidFill><a:schemeClr val=\"lt1\"/></a:solidFill></a:ln><a:effectLst/>";
}
