using System.Xml.Linq;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What macros switch on and off by one number: Chart.SetElement, what the recorder writes for the commands that add titles, axes, lines and labels; and the layouts of a chart.</summary>
static class ChartElements
{
    /// <summary>The fill and the line of labels that are callouts.</summary>
    const string CalloutLook = """
        <c:spPr xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:solidFill><a:sysClr val="window" lastClr="FFFFFF"/></a:solidFill><a:ln><a:solidFill><a:sysClr val="windowText" lastClr="000000"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:sysClr></a:solidFill></a:ln><a:effectLst/></c:spPr>
        """;

    /// <summary>Shows an axis or takes it away. Axes of a second pair are there only while a series uses them.</summary>
    public static void ShowAxis(Chart chart, AxisSort sort, bool second, bool shown)
    {
        if (AxesObject.Of(chart, sort, second) is { } axis)
            axis.Visible = shown;
        else if (shown)
            throw ExcelErrors.CannotSet("HasAxis", "Chart");
    }

    /// <summary>
    /// Chart.SetElement(MsoChartElementType). The numbers come in groups; what each does was asked of columns, lines, pies and columns in three dimensions (vbaexcel3/12, Elements).
    /// </summary>
    /// <exception cref="FreeSlate.Vba.VbaException">Error -2147467259: the chart has no such thing.</exception>
    public static void Set(ChartObject holder, int element)
    {
        var chart = holder.Chart;
        var (kind, type) = (chart.Kind, ChartGroupObject.TypeOf(chart.Kind));
        var (round, lined) = (type is 5 or -4102 or -4120, type == 4);
        // Pies have no axes, and neither they nor charts in depth trend lines and error bars.
        var flat = !round && type is not (-4098 or -4099 or -4100 or -4101 or -4103);
        void Needs(bool there)
        {
            if (!there)
                throw DrawingErrors.Failed();
        }
        switch (element)
        {
            case 0:
                chart.Title = null;
                break;
            case 1 or 2:
                chart.MakeTitle();
                chart.TitleOverlay = element == 1;
                break;
            case 100:
                chart.Legend = null;
                break;
            case >= 101 and <= 106:
                chart.LegendPlace = null;
                chart.Legend = element switch { 102 => LegendPosition.Top, 103 or 106 => LegendPosition.Left, 104 => LegendPosition.Bottom, _ => LegendPosition.Right };
                chart.LegendOverlay = element >= 105;
                break;
            case 200:
                foreach (var series in chart.Series)
                    series.Labels = null;
                break;
            case >= 201 and <= 210:
                var number = element switch { 202 => -4108, 203 => 3, 204 => 4, 205 => 2, 206 => -4131, 207 => -4152, 208 => 0, 209 => 1, _ => 5 };
                Needs(element == 201 || SeriesObject.LabelPlacesOf(kind).Others.Contains(number));
                foreach (var series in chart.Series)
                    series.Labels = (series.Labels ?? new DataLabels()) with { Position = element != 201 && ChartChoices.LabelPlaces.TryGet(number, out var place) ? place : DataLabelPosition.Automatic };
                break;
            case 211:
                // Callouts say what the point is as well.
                foreach (var series in chart.Series)
                {
                    series.Labels = (series.Labels ?? new DataLabels()) with
                    {
                        Category = true, Value = !round, Percent = round, Position = type == 5 ? DataLabelPosition.OutsideEnd : DataLabelPosition.Automatic,
                    };
                    if (chart.Extended)
                        continue;
                    // White boxes with a gray line and a tail (measured).
                    series.LabelOutline = "wedgeRectCallout";
                    var place = series.LabelLook.PlaceIn(chart.Sheet.Workbook);
                    place.Change(() =>
                    {
                        var look = place.Made;
                        look.Elements().Where(e => Dml.IsFill(e) || e.Name.LocalName is "ln" or "effectLst" or "effectDag").Remove();
                        look.Add(XElement.Parse(CalloutLook).Elements());
                    });
                }
                break;
            case >= 300 and <= 305:
                Titled(AxisSort.Category, false, element == 300, element - 300);
                break;
            case 306:
                Titled(AxisSort.Value, false, true, 0);
                break;
            case >= 307 and <= 311:
                // The first ones turn it, as the axis does by itself.
                Titled(AxisSort.Value, false, false, element < 310 ? 3 : element - 306);
                break;
            case >= 312 and <= 317:
                Titled(AxisSort.Category, true, element == 312, element - 312);
                break;
            case >= 318 and <= 323:
                Titled(AxisSort.Value, true, element == 318, element - 318);
                break;
            case >= 324 and <= 327:
                Titled(AxisSort.Series, false, element == 324, element - 324 + 2);
                break;
            case >= 328 and <= 347:
                var (which, lines) = ((element - 328) / 4, (element - 328) % 4);
                var grid = which switch { 0 => Axis(AxisSort.Value, false), 1 => Axis(AxisSort.Category, false), 2 => Axis(AxisSort.Value, true), 3 => Axis(AxisSort.Category, true), _ => Axis(AxisSort.Series, false) };
                grid.GridLines = lines is 2 or 3;
                grid.MinorGridLines = lines is 1 or 3;
                break;
            case >= 348 and <= 351:
                Shown(AxisSort.Category, false, element - 348);
                break;
            case >= 352 and <= 357:
                Scaled(AxisSort.Value, false, element - 352);
                break;
            case >= 358 and <= 361:
                Shown(AxisSort.Category, true, element - 358);
                break;
            case >= 362 and <= 367:
                Scaled(AxisSort.Value, true, element - 362);
                break;
            case >= 368 and <= 371:
                Shown(AxisSort.Series, false, element - 368);
                break;
            case >= 372 and <= 379:
                if (type != -4169)
                    throw element == 375 && !round ? ExcelErrors.MethodFailed("SetElement", "Chart") : DrawingErrors.Failed();
                Scaled(AxisSort.Category, element >= 376, (element - 372) % 4 + 2);
                break;
            case 500:
                Needs(!round);
                chart.DataTable = null;
                break;
            case 501 or 502:
                Needs(!round);
                chart.DataTable = new ChartTable { LegendKeys = element == 502 };
                break;
            case 600:
                Needs(flat);
                foreach (var series in chart.Series)
                    series.ClearTrendlines();
                break;
            case >= 601 and <= 604:
                Needs(flat);
                // It does not say of which series.
                if (chart.Series.Count != 1)
                    throw ExcelErrors.MethodFailed("SetElement", "Chart");
                foreach (var series in chart.Series)
                    series.AddTrendline(element switch { 602 => new Trendline(TrendlineKind.Exponential), 603 => new Trendline(TrendlineKind.Linear) { Forward = 2 }, 604 => new Trendline(TrendlineKind.MovingAverage), _ => new Trendline(TrendlineKind.Linear) });
                break;
            case >= 700 and <= 703:
                Needs(flat);
                foreach (var series in chart.Series)
                    series.ErrorBars = element switch { 700 => null, 701 => new ErrorBars(ErrorAmount.StandardError, 0), 702 => new ErrorBars(ErrorAmount.Percent, 5), _ => new ErrorBars(ErrorAmount.StandardDeviation) };
                break;
            case >= 800 and <= 803:
                Needs(element switch { 801 => lined || type == 1, 802 => lined, 803 => HasLines(), _ => lined || type == 1 || HasLines() });
                foreach (var group in chart.Groups)
                {
                    // One takes the place of the other.
                    if (group.DropLines != (element == 801))
                        group.DropLines = element == 801;
                    if (group.HighLowLines != (element == 802))
                        group.HighLowLines = element == 802;
                    if (group.SeriesLines != (element == 803))
                        group.SeriesLines = element == 803;
                }
                break;
            case 900 or 901:
                Needs(lined);
                foreach (var group in chart.Groups)
                {
                    if (group.UpDownBars != (element == 901))
                        group.UpDownBars = element == 901;
                }
                break;
            case 1000 or 1001:
                Needs(flat);
                chart.PlotLook.Filled = element == 1001;
                break;
            case 1100 or 1101:
                Needs(!flat && !round);
                chart.SideWall.Look.Filled = element == 1101;
                chart.BackWall.Look.Filled = element == 1101;
                break;
            case 1200 or 1201:
                Needs(!flat && !round);
                chart.Floor.Look.Filled = element == 1201;
                break;
            default:
                throw DrawingErrors.Failed();
        }

        bool HasLines() => ChartGroupObject.IsStacked(kind) || ChartGroupObject.IsPercent(kind) || kind is ChartKind.PieOfPie or ChartKind.BarOfPie;

        ChartAxis Axis(AxisSort sort, bool second) => AxesObject.Of(chart, sort, second) ?? throw DrawingErrors.Failed();

        // 1 beside the axis, 2 beneath it, 3 turned by its side, 4 letters over one another, 5 level.
        void Titled(AxisSort sort, bool second, bool goes, int how)
        {
            var axis = Axis(sort, second);
            if (goes)
            {
                axis.Title = null;
                return;
            }
            axis.MakeTitle();
            if (how is 3 or 5)
                axis.TitleText.Rotation = how == 3 ? 90 : 0;
            else if (how == 4)
                axis.TitleText.Stacked = true;
        }

        void Shown(AxisSort sort, bool second, int how)
        {
            _ = Axis(sort, second);
            ShowAxis(chart, sort, second, how != 0);
            if (how == 0)
                return;
            var axis = Axis(sort, second);
            axis.Reversed = how == 3;
            axis.Labels = how == 2 ? TickLabels.None : axis.Labels == TickLabels.None ? TickLabels.NextTo : axis.Labels;
        }

        void Scaled(AxisSort sort, bool second, int how)
        {
            _ = Axis(sort, second);
            ShowAxis(chart, sort, second, how != 0);
            if (how == 0)
                return;
            var axis = Axis(sort, second);
            axis.LogBase = how == 5 ? 10 : null;
            if (how == 5)
                return;
            axis.DisplayUnit = how switch { 2 => 1000, 3 => 1e6, 4 => 1e9, _ => null };
            if (how is >= 2 and <= 4)
                axis.DisplayUnitLabel = true;
        }
    }

    // The layouts of the gallery as Excel made them (measured with charts of 2007: vbaexcel3/12, Layouts). T, B and R are a legend at the top, beneath and at the right; x and y the axes, "-" without it, "t" with a
    // title, "G" and "g" with lines; "=" are labels of the value, the category and the share, "@" in the middle; at the end stand the gap between columns and how far they overlap.
    static readonly string[] Columns =
        ["title R yG 150 0", "title T =v y- 150 -25", "title B yG 75 -25", "B =v 75 0", "title yG yt table 150 0", "title yG yt 150 0", "R xt yG yg yt 300 0", "title xt yt 0 0", "title R xt yG yt 150 0", "title R yG 75 40", "R yG 150 0"],
        Deep = [.. Columns[..9], Columns[10]],
        Bars = [.. Columns[..4], "title yG table 150 0", "title yG yt 150 0", "R xt yG yg yt 300 0", "title R xt yG yt 150 0", "title R yG 75 40", "R yG 150 0"],
        Lines =
        [
            "title R yG yt 150 0", "title T =v y- 150 100", "title B yG 75 0", "B 75 100", "title yG yt table 150 0", "title yG yt 150 100", "R xt yG yt drop 300 100", "title B =v@ y- 150 100", "title R =v yG 75 50",
            "title R xt yG yt hilo 300 100", "x- y- 150 100", "R yG 150 0",
        ],
        Areas = ["title R yG yt", "title T yG", "title B yG", "B =v", "title yG table", "title R xt yG yg yt", "title R yG drop", "R yG"],
        Pies = ["title =cp", "title T =p", "B", "=cv", "title =c", "title R =p", "R"],
        Points =
        [
            "title R xt yG yt", "title T =cv y-", "R xG xg xt yG yg yt trend", "B", "title R =cv xt yG yt", "title R xt yG yt", "title R =cv xG yG", "title B xG yG", "title R xt yG yg yt trend", "R xG xg xt yG yg yt", "R yG",
        ],
        Nets = ["title R yG", "title T =v yG", "title T =v yG yg", "R yG"],
        Stocks = ["title yG", "=v", "title yG", "title yG table", "xt yG yg yt", "title xt yG yt", "R yG"];

    /// <summary>Chart.ApplyLayout: which pieces a chart has, by the number of a layout in Excel's gallery for its kind.</summary>
    /// <exception cref="FreeSlate.Vba.VbaException">Error -2147024809: the kind has no layout of the number.</exception>
    public static void Lay(ChartObject holder, int layout)
    {
        var chart = holder.Chart;
        var layouts = Charts.ChartMarkup.IsStock(chart.Kind) ? Stocks : ChartGroupObject.TypeOf(chart.Kind) switch
        {
            2 => Bars, 3 => Columns, 4 => Lines, 1 or -4098 => Areas, 5 or -4102 or -4120 => Pies, -4169 => Points, -4151 => Nets, _ => Deep,
        };
        if (layout < 1 || layout > layouts.Length)
            throw DrawingErrors.Bad();
        var words = layouts[layout - 1].Split(' ');
        bool Has(string word) => words.Contains(word);
        if (Has("title"))
            chart.MakeTitle();
        else
            chart.Title = null;
        chart.Legend = Has("R") ? LegendPosition.Right : Has("T") ? LegendPosition.Top : Has("B") ? LegendPosition.Bottom : null;
        chart.DataTable = Has("table") ? new ChartTable() : null;
        var said = words.FirstOrDefault(w => w[0] == '=');
        foreach (var series in chart.Series)
        {
            series.Labels = said == null ? null : new DataLabels
            {
                Value = said.Contains('v'), Category = said.Contains('c'), Percent = said.Contains('p'), Position = said.Contains('@') ? DataLabelPosition.Center : DataLabelPosition.Automatic,
            };
            if (Has("trend"))
                series.AddTrendline(new Trendline(TrendlineKind.Linear));
        }
        Axis(chart.CategoryAxis, "x");
        Axis(chart.ValueAxis, "y");
        foreach (var group in chart.Groups)
        {
            if (Has("drop"))
                group.DropLines = true;
            if (Has("hilo"))
                group.HighLowLines = true;
        }
        if (words is [.., var gap, var overlap] && int.TryParse(gap, out var between) && int.TryParse(overlap, out var over))
        {
            var group = new ChartGroupObject(holder, 0);
            group.Let("GapWidth", between);
            group.Let("Overlap", over);
        }

        void Axis(ChartAxis? axis, string name)
        {
            if (axis == null || ChartGroupObject.TypeOf(chart.Kind) == -4151 && name == "x")
                return;
            axis.Visible = !Has(name + "-");
            axis.GridLines = Has(name + "G");
            axis.MinorGridLines = Has(name + "g");
            if (Has(name + "t"))
                axis.MakeTitle();
            else
                axis.Title = null;
        }
    }
}
