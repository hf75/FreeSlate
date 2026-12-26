using FreeSlate.Vba;
using FreeSlate.Xlsx.Charts;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

/// <summary>What the mouse does over a chart (<see cref="ExcelApplication.MouseAsync"/>).</summary>
public enum ChartMouse
{
    /// <summary>A button goes down: MouseDown.</summary>
    Down,

    /// <summary>A button goes up: MouseUp.</summary>
    Up,

    /// <summary>It moves: MouseMove.</summary>
    Move,
}

// Charts and their events: what macros select in them, and what the user does with them.
public sealed partial class ExcelApplication
{
    /// <summary>The chart among cells that is active because it or a part of it is selected.</summary>
    ChartObject? ActiveOne => ActiveSheet is { } sheet ? ActiveOn(sheet) : null;

    ChartObject? ActiveOn(Worksheet sheet) => selected.TryGetValue(sheet, out var one) ? one switch
    {
        ChartPiece { Holder: { IsSheet: false, IsThere: true } holder } => holder,
        ChartFrameObject { IsThere: true } frame => ChartObject.Of(frame.Drawing),
        _ => null,
    } : null;

    /// <summary>Whether a chart is the active one.</summary>
    internal bool IsActive(ChartObject chart) => ActiveOne is { } one ? one.Identity.Equals(chart.Identity) : chart.IsSheet && ActiveSheet == chart.Sheet;

    /// <summary>Nothing but cells is selected any more: a chart that was active hears of it.</summary>
    internal async ValueTask LeaveObjectAsync()
    {
        var chart = Listens("Deactivate") ? ActiveOne : null;
        SelectedObject = null;
        if (chart != null)
            await RaiseAsync(chart, "Deactivate");
    }

    /// <summary>
    /// Selects a piece of a chart, whose chart is the active one then. A chart among cells is left and entered anew each time a macro does so; Select follows where something else is selected than before (measured).
    /// </summary>
    /// <param name="piece">The piece.</param>
    /// <param name="isFrame">Whether the chart is selected as an object among others: it is its frame then that macros get as Selection. Where nothing is said it is as it was the last time.</param>
    /// <param name="isUser">Whether the user does it, who does not leave the chart in between.</param>
    internal async ValueTask SelectPieceAsync(ChartPiece piece, bool? isFrame = false, bool isUser = false)
    {
        if (piece.Sheet != ActiveSheet)
            throw ExcelErrors.MethodFailed("Select", piece.Type.Name);
        var (before, holder, now) = (ActiveOne, piece.Holder, piece.Picked);
        var had = holder.LastPicked;
        var frame = !holder.IsSheet && (isFrame ?? had.IsFrame);
        SelectedObject = frame ? new ChartFrameObject(holder.Drawing) : piece;
        holder.LastPicked = (now ?? had.Piece, frame);
        if (!Listens("Select") && !Listens("Activate") && !Listens("Deactivate"))
            return;
        if (!holder.IsSheet && !(isUser && before != null && before.Identity.Equals(holder.Identity)))
        {
            if (before != null)
                await RaiseAsync(before, "Deactivate");
            await RaiseAsync(holder, "Activate");
        }
        if (now is var (element, first, second) && had.Piece != now)
            await RaiseAsync(holder, "Select", element, first, second);
    }

    /// <summary>A piece of a chart went: where it was selected, the chart's area is now.</summary>
    internal void Leave(ChartPiece piece)
    {
        if (SelectedObject is ChartPiece selected && Equals(selected.Identity, piece.Identity))
            SelectedObject = new ChartAreaObject(piece.Holder);
    }

    /// <summary>
    /// The user clicked a chart: the part he clicked is selected, which macros see as Selection, the chart is the active one, and its events come (Activate, Select).
    /// </summary>
    /// <param name="chart">The chart, on the sheet in front.</param>
    /// <param name="part">What he clicked (<see cref="ChartLayout.At"/>); the chart's area where none is given.</param>
    /// <param name="single">Whether a point or a label alone is meant, as by a second click; the first selects its series.</param>
    public ValueTask SelectAsync(Chart chart, ChartPart? part = null, bool single = false)
    {
        ArgumentNullException.ThrowIfNull(chart);
        var holder = ChartObject.Of(chart.Drawing);
        return SelectPieceAsync(holder.PieceOf(part, single), isUser: true);
    }

    /// <summary>The user did something with the mouse over a chart: MouseDown, MouseUp or MouseMove.</summary>
    /// <param name="chart">The chart.</param>
    /// <param name="action">What it was.</param>
    /// <param name="button">The button: 1 the left, 2 the right, 4 the middle one, 0 none.</param>
    /// <param name="keys">The keys held down, added: 1 Shift, 2 Control, 4 Alt.</param>
    /// <param name="x">Pixels from the chart's left edge.</param>
    /// <param name="y">Pixels from its top.</param>
    public ValueTask MouseAsync(Chart chart, ChartMouse action, int button, int keys, int x, int y)
    {
        ArgumentNullException.ThrowIfNull(chart);
        return RaiseAsync(ChartObject.Of(chart.Drawing), action switch { ChartMouse.Down => "MouseDown", ChartMouse.Up => "MouseUp", _ => "MouseMove" }, button, keys, x, y);
    }

    /// <summary>The user clicked a place of a chart twice: BeforeDoubleClick.</summary>
    /// <returns>True where a macro refused it: the program does not show the settings of the part then.</returns>
    public async ValueTask<bool> DoubleClickAsync(Chart chart, int x, int y)
    {
        ArgumentNullException.ThrowIfNull(chart);
        var holder = ChartObject.Of(chart.Drawing);
        var (element, first, second) = holder.ElementAt(x, y);
        VbaValue[] arguments = [element, first, second, false];
        await RaiseAsync(holder, "BeforeDoubleClick", arguments);
        return arguments[^1].ToBoolean();
    }

    /// <summary>The user clicked a chart with the right button: BeforeRightClick.</summary>
    /// <returns>True where a macro refused it: the program shows no menu then.</returns>
    public async ValueTask<bool> RightClickAsync(Chart chart)
    {
        ArgumentNullException.ThrowIfNull(chart);
        VbaValue[] arguments = [false];
        await RaiseAsync(ChartObject.Of(chart.Drawing), "BeforeRightClick", arguments);
        return arguments[^1].ToBoolean();
    }

    /// <summary>The user gave a chart another size, which the program has done already: Resize.</summary>
    public ValueTask ResizedAsync(Chart chart)
    {
        ArgumentNullException.ThrowIfNull(chart);
        return RaiseAsync(ChartObject.Of(chart.Drawing), "Resize");
    }

    /// <summary>The user pulled a point of a series to another value, in a program that lets him, and the program has changed it already: SeriesChange.</summary>
    /// <param name="chart">The chart.</param>
    /// <param name="series">The number of the series, from 1.</param>
    /// <param name="point">The number of its point, from 1.</param>
    public ValueTask PointChangedAsync(Chart chart, int series, int point)
    {
        ArgumentNullException.ThrowIfNull(chart);
        return RaiseAsync(ChartObject.Of(chart.Drawing), "SeriesChange", series, point);
    }

    /// <summary>The charts on the sheet in front whose event Calculate a macro waits for, with the values they show.</summary>
    List<(ChartObject Chart, string Values)> ChartsShown()
    {
        if (ActiveSheet is not { } sheet || !Listens("Calculate"))
            return [];
        return [.. sheet.Drawings.Where(d => d.Kind == DrawingKind.Chart).Select(ChartObject.Of).Where(c => opened.Exists(o => o is { AllowsMacros: true, Machine: { } machine } && machine.Handles(c, "Calculate")))
            .Select(c => (c, c.ValuesShown()))];
    }

    /// <summary>Raises Calculate of the charts that show other values than before what the user did.</summary>
    async ValueTask DrawnAnewAsync(List<(ChartObject Chart, string Values)> before)
    {
        foreach (var (chart, values) in before)
        {
            if (chart.Exists && chart.ValuesShown() != values)
                await RaiseAsync(chart, "Calculate");
        }
    }
}
