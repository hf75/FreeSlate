using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

// What lies where in a chart, as macros number it.
partial class ChartObject
{
    /// <summary>The numbers Excel has for the parts of a chart (XlChartItem), in the order of <see cref="ChartPartKind"/>.</summary>
    static readonly int[] Items = [2, 19, 5, 23, 16, 15, 21, 27, 7, 9, 22, 3, 18, 20, 26, 25, 8, 29, 8, 0, 30, 17, 4, 24, 12, 13, 14, 31];

    const int Nothing = 28;

    /// <summary>What lies at a place in pixels of the window from the chart's corner. The outermost belong to nothing, and four beside a line still to it (measured).</summary>
    public (int Element, int First, int Second) ElementAt(int x, int y)
    {
        var scale = Sheet.View.Zoom / 75.0;
        var (left, top, layout) = (x / scale, y / scale, Chart.Layout);
        return x < 6 || y < 3 || left > layout.Width || top > layout.Height ? (Nothing, 0, 0) : NumberOf(layout.At(left, top, 4 / scale));
    }

    /// <summary>The number of a part and the two that say which one of its kind it is.</summary>
    public (int Element, int First, int Second) NumberOf(ChartPart? part)
    {
        if (part == null)
            return (Nothing, 0, 0);
        var number = Items[(int)part.Kind];
        var counted = (part.Series ?? Chart.Series.FirstOrDefault())?.Kind is >= ChartKind.Scatter and <= ChartKind.Bubble3D;
        return part.Kind switch
        {
            // Charts whose x values are numbers tell all gridlines as those of the value axis, and the two sorts of error bars apart (measured).
            ChartPartKind.MajorGridlines or ChartPartKind.MinorGridlines when counted => (number, part.OnSecondAxis ? 2 : 1, 2),
            ChartPartKind.ErrorBars when counted => (part.Index == 1 ? 10 : 11, part.SeriesIndex + 1, 0),
            ChartPartKind.Axis or ChartPartKind.AxisTitle or ChartPartKind.UnitLabel or ChartPartKind.MajorGridlines or ChartPartKind.MinorGridlines => (number, part.OnSecondAxis ? 2 : 1, part.AxisSort),
            ChartPartKind.Series => (number, part.SeriesIndex + 1, part.Point >= 0 ? part.Point + 1 : -1),
            ChartPartKind.DataLabel => (number, part.SeriesIndex + 1, part.Point + 1),
            ChartPartKind.Trendline or ChartPartKind.TrendlineLabel => (number, part.SeriesIndex + 1, part.Index + 1),
            // The entries of the slices of a pie and of the bands of a surface are not told apart from the legend (measured).
            ChartPartKind.LegendEntry when part.Point >= 0 || part.SeriesIndex < 0 => (Items[(int)ChartPartKind.Legend], 0, 0),
            ChartPartKind.LegendEntry or ChartPartKind.LegendKey or ChartPartKind.ErrorBars or ChartPartKind.LeaderLines => (number, part.SeriesIndex + 1, 0),
            ChartPartKind.Shape => (number, part.Index + 1, 0),
            // XlPivotFieldOrientation: 1 on the rows, 2 on the columns, 3 a filter, 4 a data field.
            ChartPartKind.FieldButton => (number, part.Buttons switch { ChartFieldButtons.Axis => 1, ChartFieldButtons.Legend => 2, ChartFieldButtons.Filters => 3, _ => 4 }, part.Index + 1),
            ChartPartKind.RadarLabels or ChartPartKind.SeriesLines or ChartPartKind.UpBars or ChartPartKind.DownBars or ChartPartKind.DropLines or ChartPartKind.HighLowLines => (number, part.Group + 1, 0),
            _ => (number, 0, 0),
        };
    }
}
