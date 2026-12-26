using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The numbers macros have for what charts can be and have, beside the members of the engine's enumerations.</summary>
static class ChartChoices
{
    /// <summary>What Excel gives for a chart of several kinds (xlCombination).</summary>
    public const int Combination = -4111;

    public static readonly Choices<ChartKind> Kinds = new(
        (ChartKind.Column, 51), (ChartKind.ColumnStacked, 52), (ChartKind.ColumnPercent, 53), (ChartKind.Column3D, 54), (ChartKind.Column3DStacked, 55), (ChartKind.Column3DPercent, 56), (ChartKind.Column3DDeep, -4100),
        (ChartKind.Bar, 57), (ChartKind.BarStacked, 58), (ChartKind.BarPercent, 59), (ChartKind.Bar3D, 60), (ChartKind.Bar3DStacked, 61), (ChartKind.Bar3DPercent, 62),
        (ChartKind.Line, 4), (ChartKind.LineStacked, 63), (ChartKind.LinePercent, 64), (ChartKind.LineMarkers, 65), (ChartKind.LineMarkersStacked, 66), (ChartKind.LineMarkersPercent, 67), (ChartKind.Line3D, -4101),
        (ChartKind.Area, 1), (ChartKind.AreaStacked, 76), (ChartKind.AreaPercent, 77), (ChartKind.Area3D, -4098), (ChartKind.Area3DStacked, 78), (ChartKind.Area3DPercent, 79),
        (ChartKind.Pie, 5), (ChartKind.PieExploded, 69), (ChartKind.Pie3D, -4102), (ChartKind.Pie3DExploded, 70), (ChartKind.PieOfPie, 68), (ChartKind.BarOfPie, 71), (ChartKind.Doughnut, -4120), (ChartKind.DoughnutExploded, 80),
        (ChartKind.Scatter, -4169), (ChartKind.ScatterSmooth, 73), (ChartKind.ScatterSmoothMarkers, 72), (ChartKind.ScatterLines, 75), (ChartKind.ScatterLinesMarkers, 74), (ChartKind.Bubble, 15), (ChartKind.Bubble3D, 87),
        (ChartKind.Radar, -4151), (ChartKind.RadarMarkers, 81), (ChartKind.RadarFilled, 82), (ChartKind.StockHighLowClose, 88), (ChartKind.StockOpenHighLowClose, 89), (ChartKind.StockVolumeHighLowClose, 90),
        (ChartKind.StockVolumeOpenHighLowClose, 91), (ChartKind.Surface, 83), (ChartKind.SurfaceWireframe, 84), (ChartKind.Contour, 85), (ChartKind.ContourWireframe, 86),
        (ChartKind.Treemap, 117), (ChartKind.Histogram, 118), (ChartKind.Waterfall, 119), (ChartKind.Sunburst, 120), (ChartKind.BoxWhisker, 121), (ChartKind.Pareto, 122), (ChartKind.Funnel, 123), (ChartKind.RegionMap, 140));

    /// <summary>The kinds of columns and bars that are cylinders, cones and pyramids: seven of each, the last one in depth.</summary>
    static readonly ChartKind[] Bodies = [ChartKind.Column3D, ChartKind.Column3DStacked, ChartKind.Column3DPercent, ChartKind.Bar3D, ChartKind.Bar3DStacked, ChartKind.Bar3DPercent, ChartKind.Column3DDeep];

    static readonly ColumnShape[] BodyShapes = [ColumnShape.Cylinder, ColumnShape.Cone, ColumnShape.Pyramid];

    /// <summary>The kind a number of XlChartType means, and the shape of its columns where the number names one.</summary>
    public static (ChartKind Kind, ColumnShape? Shape)? KindOf(VbaValue number)
    {
        if (number.ToInt32() is >= 92 and <= 112 and var body)
            return (Bodies[(body - 92) % 7], BodyShapes[(body - 92) / 7]);
        return Kinds.TryGet(number, out var kind) ? (kind, null) : null;
    }

    /// <summary>The number of a kind, with columns of a shape.</summary>
    public static int NumberOf(ChartKind kind, ColumnShape shape)
    {
        var body = shape switch { ColumnShape.Cylinder => 0, ColumnShape.Cone or ColumnShape.ConeToMaximum => 1, ColumnShape.Pyramid or ColumnShape.PyramidToMaximum => 2, _ => -1 };
        if (body >= 0 && Array.IndexOf(Bodies, kind) is >= 0 and var place)
            return 92 + body * 7 + place;
        return Kinds.Of(kind) is { IsNull: false } known ? known.ToInt32() : Combination;
    }

    public static readonly Choices<LegendPosition> LegendPlaces = new((LegendPosition.Bottom, -4107), (LegendPosition.Top, -4160), (LegendPosition.Left, -4131), (LegendPosition.Right, -4152), (LegendPosition.TopRight, 2));

    public static readonly Choices<EmptyCells> Blanks = new((EmptyCells.Gap, 1), (EmptyCells.Zero, 2), (EmptyCells.Connect, 3));

    /// <summary>The signs at the points of lines.</summary>
    public static readonly Choices<MarkerSymbol> Markers = new((MarkerSymbol.Automatic, -4105), (MarkerSymbol.None, -4142), (MarkerSymbol.Picture, -4147), (MarkerSymbol.Circle, 8), (MarkerSymbol.Square, 1), (MarkerSymbol.Diamond, 2),
        (MarkerSymbol.Triangle, 3), (MarkerSymbol.Star, 5), (MarkerSymbol.Dot, -4118), (MarkerSymbol.Dash, -4115), (MarkerSymbol.Plus, 9), (MarkerSymbol.X, -4168));

    public static readonly Choices<TickMarks> Ticks = new((TickMarks.None, -4142), (TickMarks.Outside, 3), (TickMarks.Inside, 2), (TickMarks.Cross, 4));

    public static readonly Choices<TickLabels> TickPlaces = new((TickLabels.NextTo, 4), (TickLabels.High, -4127), (TickLabels.Low, -4134), (TickLabels.None, -4142));

    public static readonly Choices<DataLabelPosition> LabelPlaces = new((DataLabelPosition.Center, -4108), (DataLabelPosition.InsideEnd, 3), (DataLabelPosition.InsideBase, 4), (DataLabelPosition.OutsideEnd, 2),
        (DataLabelPosition.Above, 0), (DataLabelPosition.Below, 1), (DataLabelPosition.Left, -4131), (DataLabelPosition.Right, -4152), (DataLabelPosition.BestFit, 5), (DataLabelPosition.Automatic, -4105));

    public static readonly Choices<TrendlineKind> Trends = new((TrendlineKind.Linear, -4132), (TrendlineKind.Exponential, 5), (TrendlineKind.Logarithmic, -4133), (TrendlineKind.Polynomial, 3), (TrendlineKind.Power, 4),
        (TrendlineKind.MovingAverage, 6));

    public static readonly Choices<ErrorAmount> Amounts = new((ErrorAmount.Fixed, 1), (ErrorAmount.Percent, 2), (ErrorAmount.StandardDeviation, -4155), (ErrorAmount.StandardError, 4), (ErrorAmount.Custom, -4114));

    public static readonly Choices<ColumnShape> Shapes = new((ColumnShape.Box, 0), (ColumnShape.Pyramid, 1), (ColumnShape.PyramidToMaximum, 2), (ColumnShape.Cylinder, 3), (ColumnShape.Cone, 4), (ColumnShape.ConeToMaximum, 5));

    public static readonly Choices<AxisTimeUnit> Times = new((AxisTimeUnit.Days, 0), (AxisTimeUnit.Months, 1), (AxisTimeUnit.Years, 2));

    public static readonly Choices<AxisKind> Categories = new((AxisKind.Automatic, -4105), (AxisKind.Categories, 2), (AxisKind.Dates, 3));

    public static readonly Choices<LabelAlignment> Alignments = new((LabelAlignment.Center, -4108), (LabelAlignment.Left, -4131), (LabelAlignment.Right, -4152));

    public static readonly Choices<PieSplitKind> Splits = new((PieSplitKind.Automatic, 1), (PieSplitKind.Position, 1), (PieSplitKind.Value, 2), (PieSplitKind.Percent, 3), (PieSplitKind.Chosen, 4));

    public static readonly Choices<PictureLayout> Pictures = new((PictureLayout.Stretch, 1), (PictureLayout.Stack, 2), (PictureLayout.StackByUnit, 3));

    /// <summary>The units an axis can say its numbers in, by their numbers from -2 on.</summary>
    public static readonly double[] Units = [100, 1000, 10_000, 100_000, 1_000_000, 10_000_000, 100_000_000, 1_000_000_000, 1_000_000_000_000];
}
