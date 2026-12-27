using FreeSlate.Vba;
using FreeSlate.Xlsx.Charts;

namespace FreeSlate.Xlsx.Vba;

// What a chart tells macros of what happens to it.
partial class ChartObject
{
    /// <summary>The chart's area as Select tells it.</summary>
    internal static readonly (int Element, int First, int Second) WholeArea = (2, 0, 0);

    /// <summary>Describes the events and which of what macros do raises them (measured: vbaexcel3/23).</summary>
    static void DescribeEvents(VbaTypeBuilder<ChartObject> t)
    {
        t.Raises("Activate, Deactivate, Resize, MouseDown, MouseUp, MouseMove, BeforeRightClick, BeforeDoubleClick, Select, SeriesChange, Calculate");
        t.After("SetSourceData, ChartWizard", o => o.CalculatedAsync(2));
        t.After("PlotVisibleOnly", o => o.CalculatedAsync());
    }

    static readonly System.Runtime.CompilerServices.ConditionalWeakTable<System.Xml.Linq.XElement, System.Runtime.CompilerServices.StrongBox<((int, int, int)? Piece, bool IsFrame)>> Picks = [];

    /// <summary>What was selected of the chart last, and whether it was as an object among others: the chart knows it still when it is activated again (measured).</summary>
    internal ((int, int, int)? Piece, bool IsFrame) LastPicked
    {
        get => Picks.TryGetValue(Chart.Root, out var had) ? had.Value : (IsSheet ? WholeArea : null, false);
        set => Picks.AddOrUpdate(Chart.Root, new(value));
    }

    /// <summary>Whether the chart is still on its sheet.</summary>
    internal virtual bool IsThere => Exists && ShapeObject.IsAlive(drawing);

    /// <summary>Whether a member is at work that says itself how often the chart was calculated.</summary>
    bool isInStep;

    /// <summary>The chart shows other data than before. Excel says so once for each step in which it takes them in.</summary>
    internal async ValueTask CalculatedAsync(int times = 1)
    {
        if (isInStep)
            return;
        for (var i = 0; i < times; i++)
            await Excel.RaiseAsync(this, "Calculate");
    }

    /// <summary>All values, categories and names the chart shows, as one text to compare.</summary>
    internal string ValuesShown() => string.Join('\n', Chart.Series.Select(s => string.Join('\t', [s.Name, .. SeriesValues.Of(Sheet, s, SeriesPart.Categories).Concat(SeriesValues.Of(Sheet, s, SeriesPart.Values)).Select(v => v.IsEmpty ? "" : v.ToText())])));

    /// <summary>The object of a part of the chart, as macros get it as Selection.</summary>
    internal ChartPiece PieceOf(ChartPart? part, bool isSingle)
    {
        VbaObject? piece = null;
        try
        {
            piece = part?.Kind switch
            {
                ChartPartKind.PlotArea => Call("PlotArea").AsObject,
                ChartPartKind.Title => Call("ChartTitle").AsObject,
                ChartPartKind.Legend or ChartPartKind.LegendKey => Call("Legend").AsObject,
                ChartPartKind.DataTable => Call("DataTable").AsObject,
                ChartPartKind.Walls => Call("Walls").AsObject,
                ChartPartKind.Floor => Call("Floor").AsObject,
                ChartPartKind.LegendEntry when isSingle => Of("Legend").Call("LegendEntries", part.Index + 1).AsObject,
                ChartPartKind.LegendEntry => Call("Legend").AsObject,
                ChartPartKind.Axis => AxisOf(part),
                ChartPartKind.AxisTitle => AxisOf(part).Call("AxisTitle").AsObject,
                ChartPartKind.UnitLabel => AxisOf(part).Call("DisplayUnitLabel").AsObject,
                ChartPartKind.MajorGridlines => AxisOf(part).Call("MajorGridlines").AsObject,
                ChartPartKind.MinorGridlines => AxisOf(part).Call("MinorGridlines").AsObject,
                ChartPartKind.Series when part.Point >= 0 && isSingle => SeriesOf(part).Call("Points", part.Point + 1).AsObject,
                ChartPartKind.Series => SeriesOf(part),
                ChartPartKind.DataLabel when isSingle => SeriesOf(part).Call("Points", part.Point + 1).AsObject!.Call("DataLabel").AsObject,
                ChartPartKind.DataLabel => SeriesOf(part).Call("DataLabels").AsObject,
                ChartPartKind.ErrorBars => SeriesOf(part).Call("ErrorBars").AsObject,
                ChartPartKind.LeaderLines => SeriesOf(part).Call("LeaderLines").AsObject,
                ChartPartKind.Trendline => SeriesOf(part).Call("Trendlines", part.Index + 1).AsObject,
                ChartPartKind.TrendlineLabel => SeriesOf(part).Call("Trendlines", part.Index + 1).AsObject!.Call("DataLabel").AsObject,
                ChartPartKind.UpBars or ChartPartKind.DownBars or ChartPartKind.DropLines or ChartPartKind.SeriesLines => GroupOf(part).Call(part.Kind.ToString()).AsObject,
                ChartPartKind.HighLowLines => GroupOf(part).Call("HiLoLines").AsObject,
                _ => null,
            };
        }
        catch (VbaException)
        {
            // A part that has no object for macros selects the chart.
        }
        return piece as ChartPiece ?? new ChartAreaObject(this);

        VbaObject Of(string name) => Call(name).AsObject!;
        VbaObject AxisOf(ChartPart of) => Call("Axes", of.AxisSort, of.OnSecondAxis ? 2 : 1).AsObject!;
        VbaObject SeriesOf(ChartPart of) => Call("FullSeriesCollection", of.SeriesIndex + 1).AsObject!;
        VbaObject GroupOf(ChartPart of) => Call("ChartGroups", of.Group + 1).AsObject!;
    }
}
