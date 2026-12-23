using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What macros switch on and off by one number: Chart.SetElement, what the recorder writes for the commands that add titles, axes, lines and labels; and the layouts of a chart.</summary>
static class ChartElements
{
    /// <summary>Shows an axis or takes it away. Axes of a second pair are there only while a series uses them.</summary>
    public static void ShowAxis(Chart chart, AxisSort sort, bool second, bool shown)
    {
        if (AxesObject.Of(chart, sort, second) is { } axis)
            axis.Visible = shown;
        else if (shown)
            throw ExcelErrors.CannotSet("HasAxis", "Chart");
    }

    /// <summary>
    /// Chart.SetElement(MsoChartElementType). The numbers come in groups: what each does is what its name says, decided from the names and not measured one by one. For 306, which stands for both "no title of
    /// the value axis" and "beside the axis", a title comes where there is none and goes where there is one.
    /// </summary>
    /// <exception cref="FreeSlate.Vba.VbaException">Error 1004: the chart has no such thing.</exception>
    public static void Set(ChartObject holder, int element)
    {
        var chart = holder.Chart;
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
            case >= 201 and <= 211:
                foreach (var series in chart.Series)
                {
                    series.Labels = (series.Labels ?? new DataLabels()) with
                    {
                        Position = element switch
                        {
                            202 => DataLabelPosition.Center, 203 => DataLabelPosition.InsideEnd, 204 => DataLabelPosition.InsideBase, 205 => DataLabelPosition.OutsideEnd, 206 => DataLabelPosition.Left,
                            207 => DataLabelPosition.Right, 208 => DataLabelPosition.Above, 209 => DataLabelPosition.Below, 210 => DataLabelPosition.BestFit, _ => DataLabelPosition.Automatic,
                        },
                    };
                }
                break;
            case >= 300 and <= 305:
                Titled(AxisSort.Category, false, element == 300, element - 300);
                break;
            case 306:
                Titled(AxisSort.Value, false, Axis(AxisSort.Value, false).HasTitle, 1);
                break;
            case >= 307 and <= 311:
                Titled(AxisSort.Value, false, false, element - 306);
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
                var (lined, lines) = ((element - 328) / 4, (element - 328) % 4);
                var grid = lined switch { 0 => Axis(AxisSort.Value, false), 1 => Axis(AxisSort.Category, false), 2 => Axis(AxisSort.Value, true), 3 => Axis(AxisSort.Category, true), _ => Axis(AxisSort.Series, false) };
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
                Scaled(AxisSort.Category, element >= 376, (element - 372) % 4 + 2);
                break;
            case 500:
                chart.DataTable = null;
                break;
            case 501 or 502:
                chart.DataTable = new ChartTable { LegendKeys = element == 502 };
                break;
            case 600:
                foreach (var series in chart.Series)
                    series.ClearTrendlines();
                break;
            case >= 601 and <= 604:
                foreach (var series in chart.Series)
                    series.AddTrendline(element switch { 602 => new Trendline(TrendlineKind.Exponential), 603 => new Trendline(TrendlineKind.Linear) { Forward = 2 }, 604 => new Trendline(TrendlineKind.MovingAverage), _ => new Trendline(TrendlineKind.Linear) });
                break;
            case >= 700 and <= 703:
                foreach (var series in chart.Series)
                    series.ErrorBars = element switch { 700 => null, 701 => new ErrorBars(ErrorAmount.StandardError, 0), 702 => new ErrorBars(ErrorAmount.Percent, 5), _ => new ErrorBars(ErrorAmount.StandardDeviation) };
                break;
            case >= 800 and <= 804:
                foreach (var group in chart.Groups)
                {
                    if (element == 800)
                    {
                        if (group.DropLines)
                            group.DropLines = false;
                        if (group.HighLowLines)
                            group.HighLowLines = false;
                        if (group.SeriesLines)
                            group.SeriesLines = false;
                        continue;
                    }
                    if (element is 801 or 804)
                        group.DropLines = true;
                    if (element is 802 or 804)
                        group.HighLowLines = true;
                    if (element == 803)
                        group.SeriesLines = true;
                }
                break;
            case 900 or 901:
                foreach (var group in chart.Groups)
                {
                    if (group.UpDownBars != (element == 901))
                        group.UpDownBars = element == 901;
                }
                break;
            case 1000 or 1001:
                chart.PlotLook.Filled = element == 1001;
                break;
            case 1100 or 1101:
                chart.SideWall.Look.Filled = element == 1101;
                chart.BackWall.Look.Filled = element == 1101;
                break;
            case 1200 or 1201:
                chart.Floor.Look.Filled = element == 1201;
                break;
            default:
                throw ExcelErrors.MethodFailed("SetElement", "Chart");
        }

        ChartAxis Axis(AxisSort sort, bool second) => AxesObject.Of(chart, sort, second) ?? throw ExcelErrors.MethodFailed("SetElement", "Chart");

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
            ShowAxis(chart, sort, second, how != 0);
            if (how == 0)
                return;
            var axis = Axis(sort, second);
            axis.Reversed = how == 3;
            axis.Labels = how == 2 ? TickLabels.None : axis.Labels == TickLabels.None ? TickLabels.NextTo : axis.Labels;
        }

        void Scaled(AxisSort sort, bool second, int how)
        {
            ShowAxis(chart, sort, second, how != 0);
            if (how == 0)
                return;
            var axis = Axis(sort, second);
            axis.LogBase = how == 5 ? 10 : null;
            axis.DisplayUnit = how switch { 2 => 1000, 3 => 1e6, 4 => 1e9, _ => null };
            if (how is >= 2 and <= 4)
                axis.DisplayUnitLabel = true;
        }
    }

    /// <summary>
    /// Chart.ApplyLayout: which pieces a chart has, by the number of a layout in Excel's gallery. The layouts are told here for columns, bars, lines and areas, and for pies, after what the pictures of the
    /// gallery show; not measured piece by piece.
    /// </summary>
    public static void Lay(ChartObject holder, int layout)
    {
        var chart = holder.Chart;
        var round = chart.Kind is >= ChartKind.Pie and <= ChartKind.DoughnutExploded;
        if (layout < 1 || layout > (round ? 7 : 11))
            throw ExcelErrors.MethodFailed("ApplyLayout", "Chart");
        void Title(bool on)
        {
            if (on)
                chart.MakeTitle();
            else
                chart.Title = null;
        }
        void Labels(DataLabels? labels)
        {
            foreach (var series in chart.Series)
                series.Labels = labels;
        }
        if (round)
        {
            Title(layout is 1 or 2 or 5 or 6);
            chart.Legend = layout switch { 2 => LegendPosition.Top, 3 => LegendPosition.Bottom, 6 or 7 => LegendPosition.Right, _ => null };
            Labels(layout switch
            {
                1 => new DataLabels { Value = false, Category = true, Percent = true }, 2 or 6 => new DataLabels { Value = false, Percent = true }, 4 => new DataLabels { Category = true }, 5 => new DataLabels { Value = false, Category = true }, _ => null,
            });
            return;
        }
        Title(layout is 1 or 2 or 3 or 5 or 6 or 8 or 9 or 10);
        chart.Legend = layout switch { 1 or 6 or 7 or 9 or 10 or 11 => LegendPosition.Right, 2 => LegendPosition.Top, 3 or 4 => LegendPosition.Bottom, _ => null };
        Labels(layout is 2 or 4 or 10 ? new DataLabels() : null);
        chart.DataTable = layout == 5 ? new ChartTable() : null;
        if (chart.ValueAxis is { } values)
        {
            values.Visible = layout != 2;
            values.GridLines = layout is not (2 or 4 or 8);
            values.MinorGridLines = layout == 7;
            if (layout is 5 or 6 or 7 or 8 or 9)
                values.MakeTitle();
            else
                values.Title = null;
        }
        if (chart.CategoryAxis is { } categories)
        {
            if (layout is 7 or 8 or 9)
                categories.MakeTitle();
            else
                categories.Title = null;
        }
        if (chart.Groups is [{ GapWidth: not null } columns, ..])
            columns.GapWidth = layout switch { 8 => 0, 2 or 4 or 10 => 75, _ => 150 };
    }
}
