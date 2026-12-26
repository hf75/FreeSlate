namespace FreeSlate.Xlsx;

/// <summary>The kinds of charts, as Excel's dialog for inserting one lists them.</summary>
public enum ChartKind
{
    /// <summary>Columns beside one another (Excel's clustered column).</summary>
    Column,
    ColumnStacked,
    /// <summary>Columns stacked to a hundred percent.</summary>
    ColumnPercent,
    Column3D,
    Column3DStacked,
    Column3DPercent,
    /// <summary>Columns in rows behind one another, with an axis of the series.</summary>
    Column3DDeep,
    Bar,
    BarStacked,
    BarPercent,
    Bar3D,
    Bar3DStacked,
    Bar3DPercent,
    Line,
    LineStacked,
    LinePercent,
    LineMarkers,
    LineMarkersStacked,
    LineMarkersPercent,
    Line3D,
    Area,
    AreaStacked,
    AreaPercent,
    Area3D,
    Area3DStacked,
    Area3DPercent,
    Pie,
    PieExploded,
    Pie3D,
    Pie3DExploded,
    /// <summary>A pie whose last slices a second, smaller pie shows.</summary>
    PieOfPie,
    /// <summary>A pie whose last slices a stacked column beside it shows.</summary>
    BarOfPie,
    Doughnut,
    DoughnutExploded,
    /// <summary>Points alone.</summary>
    Scatter,
    ScatterSmooth,
    ScatterSmoothMarkers,
    ScatterLines,
    ScatterLinesMarkers,
    Bubble,
    Bubble3D,
    Radar,
    RadarMarkers,
    RadarFilled,
    /// <summary>Highest, lowest and closing price, in three series.</summary>
    StockHighLowClose,
    /// <summary>Opening, highest, lowest and closing price, in four series.</summary>
    StockOpenHighLowClose,
    /// <summary>The volume as columns, and highest, lowest and closing price on a second axis, in four series.</summary>
    StockVolumeHighLowClose,
    /// <summary>The volume as columns, and opening, highest, lowest and closing price on a second axis, in five series.</summary>
    StockVolumeOpenHighLowClose,
    Surface,
    SurfaceWireframe,
    /// <summary>A surface seen from above.</summary>
    Contour,
    ContourWireframe,
    /// <summary>Columns that begin where the ones before end: how a sum comes about. This kind and those after it are the ones Excel 2016 and 2019 brought.</summary>
    Waterfall,
    /// <summary>Bars beneath one another, each in the middle: how many are left from step to step.</summary>
    Funnel,
    /// <summary>Rectangles within those of their groups, as large as the values.</summary>
    Treemap,
    /// <summary>Rings of groups around their parts.</summary>
    Sunburst,
    /// <summary>Columns that count the values of intervals.</summary>
    Histogram,
    /// <summary>A histogram, or sums of categories, from the largest to the smallest, with a line of their sums.</summary>
    Pareto,
    /// <summary>Boxes that show how values spread: their quartiles, their mean and what lies far off.</summary>
    BoxWhisker,
    /// <summary>A map whose countries or regions are filled by their values.</summary>
    RegionMap,
    /// <summary>A chart this list does not name: a combination of several kinds.</summary>
    Other,
}

/// <summary>Where a chart's legend stands.</summary>
public enum LegendPosition
{
    Bottom,
    Top,
    Right,
    Left,
    TopRight,
}

/// <summary>What a chart draws for a cell without a value.</summary>
public enum EmptyCells
{
    Gap,
    Zero,
    /// <summary>A line goes on from the value before to the value after.</summary>
    Connect,
}

/// <summary>The signs that mark the points of a line.</summary>
public enum MarkerSymbol
{
    None,
    Automatic,
    Circle,
    Square,
    Diamond,
    Triangle,
    X,
    Star,
    Dot,
    Dash,
    Plus,

    /// <summary>A picture: the marker is filled with it.</summary>
    Picture,
}

/// <summary>The marks an axis has at its units.</summary>
public enum TickMarks
{
    None,
    Outside,
    Inside,
    Cross,
}

/// <summary>Where an axis has its labels.</summary>
public enum TickLabels
{
    /// <summary>Beside the axis.</summary>
    NextTo,
    /// <summary>At the chart's far side.</summary>
    High,
    /// <summary>At the chart's near side.</summary>
    Low,
    None,
}

/// <summary>Where the labels of a series' points stand.</summary>
public enum DataLabelPosition
{
    /// <summary>Where the kind of chart puts them.</summary>
    Automatic,
    Center,
    InsideEnd,
    InsideBase,
    OutsideEnd,
    Above,
    Below,
    Left,
    Right,
    BestFit,
}

/// <summary>What the labels of a series' points say, and where. Labels that say nothing are none.</summary>
public sealed record DataLabels
{
    public bool Value { get; init; } = true;

    /// <summary>The category, or the x value.</summary>
    public bool Category { get; init; }

    public bool Series { get; init; }

    /// <summary>A slice's share of its pie.</summary>
    public bool Percent { get; init; }

    public bool BubbleSize { get; init; }

    public bool LegendKey { get; init; }

    public DataLabelPosition Position { get; init; }

    /// <summary>What stands between the parts of a label; null for the user's list separator.</summary>
    public string? Separator { get; init; }

    /// <summary>The number format in the notation of files; null for that of the cells.</summary>
    public string? NumberFormat { get; init; }
}

/// <summary>The kinds of lines that show where a series' values tend to.</summary>
public enum TrendlineKind
{
    Linear,
    Exponential,
    Logarithmic,
    Polynomial,
    Power,
    MovingAverage,
}

/// <summary>A line that shows where a series' values tend to.</summary>
/// <param name="Order">The degree of a polynomial (2 to 6), or how many values a moving average takes.</param>
public sealed record Trendline(TrendlineKind Kind, int Order = 2)
{
    /// <summary>The name the legend shows; null for one Excel makes.</summary>
    public string? Name { get; init; }

    /// <summary>How many periods the line goes on beyond the last value, and before the first.</summary>
    public double Forward { get; init; }

    public double Backward { get; init; }

    /// <summary>Where the line crosses the value axis; null for where it comes to.</summary>
    public double? Intercept { get; init; }

    public bool ShowEquation { get; init; }

    public bool ShowRSquared { get; init; }
}

/// <summary>What the length of error bars comes from.</summary>
public enum ErrorAmount
{
    /// <summary>A value alike for every point.</summary>
    Fixed,
    /// <summary>A percentage of each point's value.</summary>
    Percent,
    /// <summary>So many standard deviations of the series.</summary>
    StandardDeviation,
    StandardError,
    /// <summary>An amount for each point, from cells or written out.</summary>
    Custom,
}

/// <summary>Bars that show how far a series' values may be off.</summary>
/// <param name="Value">The amount, the percentage or the number of deviations; nothing for the standard error.</param>
public sealed record ErrorBars(ErrorAmount Amount, double Value = 1)
{
    public bool Plus { get; init; } = true;

    public bool Minus { get; init; } = true;

    /// <summary>Whether the bars end in a cross line.</summary>
    public bool Cap { get; init; } = true;

    /// <summary>For amounts of their own: the cells of those the bars go up by, or numbers in braces: Data!C2:C5, {1,2,3}. Null for none.</summary>
    public string? PlusValues { get; init; }

    /// <summary>The same for those the bars go down by.</summary>
    public string? MinusValues { get; init; }
}
