using FreeSlate.Vba;
using FreeSlate.Xlsx.Shapes;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Chart: a chart among the cells of a sheet, or, as a <see cref="ChartSheetObject"/>, a sheet that is one.</summary>
partial class ChartObject(SheetDrawing drawing) : SheetObject(drawing.Sheet), IDrawn
{
    readonly int number = drawing.Number;

    /// <summary>What a chart sheet has as every sheet has it.</summary>
    static readonly VbaType AsSheet = VbaType.Of<SheetObject>("Chart", t => Describe(t, "Chart"));

    /// <summary>One type for both: programs that declare a variable As Chart are bound to its members before they know which it is.</summary>
    public static readonly VbaType Described = VbaType.Of<ChartObject>("Chart", t =>
    {
        Describe(t, "Chart");
        // As an object among cells it has less of a sheet: what only sheets have raises error 1004.
        Told("Name As String", o => $"{o.Sheet.Name} {o.Drawing.Name}");
        foreach (var signature in new[] { "Index As Long", "CodeName As String", "Visible As XlSheetVisibility", "ProtectContents As Boolean", "ProtectDrawingObjects As Boolean", "ProtectionMode As Boolean", "Next As Object", "Previous As Object", "Tab As Tab", "PrintedCommentPages As Long" })
            Told(signature, _ => throw ExcelErrors.CannotGet(signature.Split(' ')[0], "Chart"));
        foreach (var signature in new[] { "Name As String", "Visible As XlSheetVisibility", "_CodeName As String" })
        {
            var name = signature.Split(' ')[0];
            t.Let(signature, (o, value) =>
            {
                if (!o.IsSheet)
                    throw ExcelErrors.CannotSet(name, "Chart");
                AsSheet.Find(name)!.Call(o, null, VbaMemberKinds.Let, [value]);
            });
        }
        // The one that is active already refuses it (measured).
        Done("Activate", async (o, _) =>
        {
            if (o.Excel.IsActive(o))
                throw ExcelErrors.MethodFailed("Activate", "Chart");
            await o.PickAsync();
        });
        Done("Select([Replace])", async (o, _) => await o.PickAsync());
        foreach (var signature in new[] { "Copy([Before], [After])", "Move([Before], [After])", "Delete" })
            Done(signature, (_, _) => throw ExcelErrors.MethodFailed(signature.Split('(')[0], "Chart"));
        foreach (var signature in new[] { "Protect([Password], [DrawingObjects], [Contents], [Scenarios], [UserInterfaceOnly])", "Unprotect([Password])" })
            Done(signature, (_, _) => default);
        foreach (var signature in new[] { $"PrintOut({WindowObject.PrintParameters})", "PrintPreview([EnableChanges])" })
            Done(signature, (_, _) => throw ExcelErrors.NotDone("printing a chart among cells by itself"));
        t.Get("PageSetup As PageSetup", o => o.IsSheet ? new PageSetupObject(o.Sheet) : throw ExcelErrors.NotDone("printing a chart among cells by itself"));
        DescribeChart(t);
        DescribeEvents(t);
        t.Inherits(Shared);

        void Told(string signature, Func<ChartObject, VbaValue> among)
        {
            var name = signature.Split(' ')[0];
            t.Get(signature, o => o.IsSheet ? AsSheet.Find(name)!.Call(o, null, VbaMemberKinds.Get, []) : among(o));
        }

        void Done(string signature, Func<ChartObject, VbaArguments, ValueTask> among)
        {
            var name = signature.Split('(')[0];
            t.Method(signature, (o, a) =>
            {
                if (!o.IsSheet)
                    return among(o, a);
                return AsSheet.Find(name)!.method!.Invoke(o, a, out _, out var waiting) ? default : Awaited(waiting);
            });
        }

        static async ValueTask Awaited(ValueTask<VbaValue> waiting) => await waiting;
    });

    /// <summary>The object of the chart on its sheet.</summary>
    public SheetDrawing Drawing => ShapeObject.Alive(drawing);

    public virtual IReadOnlyList<SheetDrawing> Drawings => [Drawing];

    /// <summary>The chart itself.</summary>
    public Chart Chart
    {
        get
        {
            // It shows what the formulas of its cells give, so those put off are worked out first.
            Excel.Settle(Book);
            return Drawing.Chart ?? throw ExcelErrors.Deleted();
        }
    }

    public override object Identity => (OriginSheet, number, nameof(ChartObject));

    public override bool IsSheet => false;

    public override VbaObject? Parent => new ChartFrameObject(Drawing);

    /// <summary>What the shapes in the chart stand on, where places count from as macros are told those of its other pieces.</summary>
    public Worksheet Canvas => ChartCanvas.Of(Drawing, ChartCanvas.Told);

    public override VbaType Type => Described;

    /// <summary>Has the chart be the active one: its area is selected.</summary>
    public virtual ValueTask PickAsync() => Excel.SelectPieceAsync(new ChartAreaObject(this));

    /// <summary>The chart of an object on a sheet; none has error 438 as Excel gives it for "Chart" of other shapes.</summary>
    public static ChartObject Of(SheetDrawing drawing) => drawing.Sheet.Kind == SheetKind.Chart ? new ChartSheetObject(drawing.Sheet) : new ChartObject(drawing);
}

/// <summary>Chart: a sheet that is a chart and nothing else.</summary>
sealed class ChartSheetObject(Worksheet sheet) : ChartObject(sheet.Drawings.FirstOrDefault(d => d.Kind == DrawingKind.Chart) ?? throw ExcelErrors.Failed("The sheet has no chart."))
{
    public override IReadOnlyList<SheetDrawing> Drawings => [];

    public override object Identity => OriginSheet;

    public override bool IsSheet => true;

    public override VbaObject? Parent => new WorkbookObject(Book);

    public override ValueTask PickAsync() => Excel.ActivateAsync(Sheet);
}

/// <summary>ChartObject: the frame a chart has among the cells of a sheet.</summary>
sealed class ChartFrameObject(SheetDrawing drawing) : ChartFrames(drawing.Sheet)
{
    readonly int number = drawing.Number;

    public static readonly VbaType Described = VbaType.Of<ChartFrameObject>("ChartObject", t =>
    {
        DescribeFrames(t);
        t.Property("Name As String", o => ShapeNames.Told(o.Drawing), (o, value) => ShapeObject.Rename(o.Excel, o.Drawing, value.ToText() is { Length: > 0 } name ? name : throw ExcelErrors.CannotSet("Name", "ChartObject")));
        t.Get("Index As Long", o => All(o.Sheet).TakeWhile(d => d.Number != o.number).Count() + 1);
        t.Get("ZOrder As Long", o => ShapeObject.PlaceInOrder(o.Drawing));
        t.Get("TopLeftCell As Range", o => new RangeObject(o.Sheet, new RangeRef(o.Drawing.Corners.First)));
        t.Get("BottomRightCell As Range", o => new RangeObject(o.Sheet, new RangeRef(o.Drawing.Corners.Last)));
        t.Get("Chart As Chart", o => ChartObject.Of(o.Drawing));
        t.Method("Activate", async (o, _) => await o.Excel.SelectPieceAsync(new ChartAreaObject(ChartObject.Of(o.Drawing)), true));
        t.Inherits(Shared);
    });

    /// <summary>Whether the chart is still on its sheet.</summary>
    internal bool IsThere => Exists && ShapeObject.IsAlive(drawing);

    public SheetDrawing Drawing => ShapeObject.Alive(drawing);

    public override IReadOnlyList<SheetDrawing> Drawings => [Drawing];

    public override object Identity => (OriginSheet, number, nameof(ChartFrameObject));

    public override VbaType Type => Described;
}

/// <summary>What the frames of one chart and of several have alike.</summary>
abstract class ChartFrames(Worksheet sheet) : SheetPart(sheet), IDrawn
{
    public abstract IReadOnlyList<SheetDrawing> Drawings { get; }

    public override VbaObject? Parent => Excel.ObjectOf(Sheet);

    /// <summary>The charts among the cells of a sheet, those in groups left out.</summary>
    public static IEnumerable<SheetDrawing> All(Worksheet sheet) => sheet.DrawingsLeft.Where(d => d.Kind == DrawingKind.Chart);

    VbaValue Told(Func<SheetDrawing, VbaValue> read) => Drawings is [var first, ..] ? read(first) : throw ExcelErrors.Failed();

    void Each(Action<SheetDrawing> change)
    {
        foreach (var drawing in Drawings)
            change(drawing);
    }

    protected static void DescribeFrames<T>(VbaTypeBuilder<T> t) where T : ChartFrames
    {
        t.Property("Left As Double", o => o.Told(d => d.Left), (o, value) => o.Each(d => ShapeObject.Put(d, value.ToDouble(), d.Top, d.Width, d.Height)));
        t.Property("Top As Double", o => o.Told(d => d.Top), (o, value) => o.Each(d => ShapeObject.Put(d, d.Left, value.ToDouble(), d.Width, d.Height)));
        t.Property("Width As Double", o => o.Told(d => d.Width), (o, value) => o.Each(d => ShapeObject.Put(d, d.Left, d.Top, Math.Max(0, value.ToDouble()), d.Height)));
        t.Property("Height As Double", o => o.Told(d => d.Height), (o, value) => o.Each(d => ShapeObject.Put(d, d.Left, d.Top, d.Width, Math.Max(0, value.ToDouble()))));
        t.Property("OnAction As String", o => o.Told(d => ControlMembers.ActionOf(d)), (o, value) => o.Each(d => ControlMembers.SetAction(d, value.ToText())));
        t.Property("Locked As Boolean", o => o.Told(d => d.Locked), (o, value) => o.Each(d => d.Locked = value.ToBoolean()));
        t.Property("Placement", o => o.Told(d => (int)d.Placement + 1), (o, value) =>
        {
            var placement = value.ToInt32() is >= 1 and <= 3 and var number ? (DrawingPlacement)(number - 1) : throw ExcelErrors.CannotSet("Placement", o.Type.Name);
            o.Each(d => d.Placement = placement);
        });
        t.Property("PrintObject As Boolean", o => o.Told(d => d.Prints), (o, value) => o.Each(d => d.Prints = value.ToBoolean()));
        t.Property("Visible As Boolean", o => o.Told(d => !d.Hidden), (o, value) => o.Each(d => d.Hidden = !value.ToBoolean()));
        t.Property("RoundedCorners As Boolean", o => o.Told(d => d.Chart!.RoundedCorners), (o, value) => o.Each(d => d.Chart!.RoundedCorners = value.ToBoolean()));
        t.Property("Shadow As Boolean", o => o.Told(d => new EffectFormat(d.Chart!.Look.PlaceIn(d.Sheet.Workbook)).HasShadow), (o, value) => o.Each(d => new EffectFormat(d.Chart!.Look.PlaceIn(d.Sheet.Workbook)).HasShadow = value.ToBoolean()));
        // Of one chart they are those of its area (measured).
        t.Get("Border As Border", o => o.Drawings is [var only] ? new ChartAreaObject(ChartObject.Of(only)).Call("Border") : new DrawnBorderObject(o, o.Looks, true));
        t.Get("Interior As Interior", o => o.Drawings is [var only] ? new ChartAreaObject(ChartObject.Of(only)).Call("Interior") : new DrawnInteriorObject(o, o.Looks));
        t.Get("ShapeRange As ShapeRange", o => new ShapeRangeObject(o.Sheet, o.Drawings));
        t.Kept("Enabled As Boolean", true);
        t.Kept("ProtectChartObject As Boolean", false);
        t.Method("BringToFront", o => o.Each(d => d.BringToFront()));
        t.Method("SendToBack", o =>
        {
            foreach (var drawing in o.Drawings.Reverse())
                drawing.SendToBack();
        });
        t.Method("Delete", async (o, _) =>
        {
            foreach (var drawing in o.Drawings.ToList())
            {
                if (o.Excel.IsActive(ChartObject.Of(drawing)))
                    await o.Excel.LeaveObjectAsync();
                ShapeObject.Delete(o.Excel, drawing);
            }
        });
        t.Method("Select([Replace])", async (o, a) => await o.Excel.SelectDrawingsAsync(o.Sheet, o.Drawings, a.Flag(0, true), true));
        t.After("Width, Height", o => o.ResizedAsync());
        // Excel hands over the copy as a shape, not as a chart object (measured).
        t.Method("Duplicate As Object", o => new ShapeObject(ShapeObject.Doubled(o.Drawings is [var first, ..] ? first : throw ExcelErrors.Failed())));
        DrawingClips.Describe(t, o => o.Drawings);
    }

    async ValueTask ResizedAsync()
    {
        foreach (var drawing in Drawings)
            await Excel.RaiseAsync(ChartObject.Of(drawing), "Resize");
    }

    LookPlaces Looks => new(Book, _ => [.. Drawings.Select(d => d.Chart!.Look.PlaceIn(Book))]);
}

/// <summary>ChartObjects: the charts among the cells of a sheet, or some of them.</summary>
sealed class ChartFramesObject(Worksheet sheet, IReadOnlyList<SheetDrawing>? some = null) : ChartFrames(sheet)
{
    public static readonly VbaType Described = VbaType.Of<ChartFramesObject>("ChartObjects", t =>
    {
        DescribeFrames(t);
        t.Get("Count As Long", o => o.Drawings.Count);
        t.Method("Item(Index) As Object", (o, a) => o.Find(a[0]));
        t.Default("Item");
        t.Each(o => o.Drawings.Select(d => (VbaValue)new ChartFrameObject(d)));
        t.Method("Add(Left As Double, Top As Double, Width As Double, Height As Double) As ChartObject", (o, a) =>
        {
            var made = ChartMaking.Empty(o.Sheet, Math.Max(0, a[0].ToDouble()), Math.Max(0, a[1].ToDouble()), a[2].ToDouble(), a[3].ToDouble());
            o.Excel.Begin(made.Chart!);
            return new ChartFrameObject(made);
        });
        t.Method("Group As GroupObject", o => OldObject.Of(o.Sheet.Group([.. o.Drawings])));
        t.Inherits(Shared);
    });

    public override IReadOnlyList<SheetDrawing> Drawings => some ?? [.. All(Sheet)];

    public override VbaType Type => Described;

    /// <summary>One of them by its place among the charts or its name, or several by an array.</summary>
    VbaValue Find(VbaValue index)
    {
        var all = Drawings;
        try
        {
            return index.IsArray ? new ChartFramesObject(Sheet, ShapesObject.Several(index, i => ShapesObject.Find(Excel, all, i))) : new ChartFrameObject(ShapesObject.Find(Excel, all, index));
        }
        // A name that is not there is told otherwise than a number beyond the last (measured: vbaexcel3/10, Added).
        catch (VbaException e) when (e.Number == DrawingErrors.Bad().Number && !index.IsArray && !index.IsText)
        {
            throw ExcelErrors.CannotGet("ChartObjects", "Worksheet");
        }
    }

    /// <summary>What a sheet gives for "ChartObjects" and "ChartObjects(1)".</summary>
    public static VbaValue Of(Worksheet sheet, VbaArguments a) => new ChartFramesObject(sheet) is var all && a.Has(0) ? all.Find(a[0]) : all;
}

/// <summary>How macros come to new charts.</summary>
static class ChartMaking
{
    /// <summary>A chart without series, as ChartObjects.Add makes one: columns, no title, but a legend; in the plain looks charts had until 2010 (measured).</summary>
    public static SheetDrawing Empty(Worksheet sheet, double left, double top, double width, double height)
    {
        var made = sheet.AddChart(ChartKind.Column, FreeCell(sheet), left, top, Math.Max(1, width), Math.Max(1, height));
        while (made.AllSeries is [var first, ..])
            first.Delete();
        made.Plain();
        return made.Drawing;
    }

    /// <summary>
    /// A chart of the cells that are selected: those around the active cell where only one is, as Excel finds data for a chart. Where they are empty the chart has no series. Decided by what Excel's commands
    /// for charts do, not measured one by one.
    /// </summary>
    public static SheetDrawing FromSelection(ExcelApplication excel, Worksheet sheet, ChartKind kind, double? left, double? top, double? width, double? height, bool fresh)
    {
        // A cell of a pivot table has the chart show the table, one without fields as well (measured).
        var table = sheet == excel.ActiveSheet ? sheet.PivotTables.FirstOrDefault(t => sheet.Selection.Any(a => t.Filled.Exists(f => f.Intersects(a)))) : null;
        var data = table != null ? null : DataAround(excel, sheet);
        if (table != null)
            Pivot.ModelCharts.Check(kind);
        var (wide, high) = (width ?? 360, height ?? 216);
        var place = left is { } l && top is { } o ? (l, o) : Middle(excel, sheet, wide, high);
        var made = sheet.AddChart(kind, data ?? FreeCell(sheet), Math.Max(0, left ?? place.Item1), Math.Max(0, top ?? place.Item2), Math.Max(1, wide), Math.Max(1, high));
        if (data == null)
        {
            while (made.AllSeries is [var first, ..])
                first.Delete();
        }
        if (!fresh)
            made.Plain();
        if (table != null)
            Pivot.PivotCharts.Show(made, table);
        return made.Drawing;
    }

    /// <summary>The cells a chart takes when nothing is said: the selection, or for a single cell the block around it; null for empty ones.</summary>
    public static string? DataAround(ExcelApplication excel, Worksheet sheet)
    {
        if (!sheet.HasCells || sheet != excel.ActiveSheet && sheet.Workbook != excel.ActiveWorkbook)
            return null;
        IReadOnlyList<RangeRef> areas = sheet.Selection;
        if (areas is [{ Rows: 1, Columns: 1 }])
            areas = [Around(sheet, sheet.ActiveCell)];
        return areas.Any(area => Filled(sheet, area)) ? string.Join(",", areas.Select(a => a.ToString())) : null;
    }

    static bool Filled(Worksheet sheet, RangeRef area)
    {
        if (sheet.UsedRange is not { } used)
            return false;
        for (var row = Math.Max(area.Row, used.Row); row <= Math.Min(area.LastRow, used.LastRow); row++)
        {
            for (var column = Math.Max(area.Column, used.Column); column <= Math.Min(area.LastColumn, used.LastColumn); column++)
            {
                if (!sheet[row, column].IsEmpty)
                    return true;
            }
        }
        return false;
    }

    /// <summary>The block of filled cells a cell stands in: it grows until an empty line lies around it.</summary>
    static RangeRef Around(Worksheet sheet, CellRef cell)
    {
        var area = new RangeRef(cell);
        while (true)
        {
            var wider = new RangeRef(Math.Max(0, area.Row - 1), Math.Max(0, area.Column - 1), Math.Min(Grid.Rows - 1, area.LastRow + 1), Math.Min(Grid.Columns - 1, area.LastColumn + 1));
            var (row, column, lastRow, lastColumn) = (area.Row, area.Column, area.LastRow, area.LastColumn);
            if (wider.Row < area.Row && Filled(sheet, new RangeRef(wider.Row, wider.Column, wider.Row, wider.LastColumn)))
                row = wider.Row;
            if (wider.LastRow > area.LastRow && Filled(sheet, new RangeRef(wider.LastRow, wider.Column, wider.LastRow, wider.LastColumn)))
                lastRow = wider.LastRow;
            if (wider.Column < area.Column && Filled(sheet, new RangeRef(wider.Row, wider.Column, wider.LastRow, wider.Column)))
                column = wider.Column;
            if (wider.LastColumn > area.LastColumn && Filled(sheet, new RangeRef(wider.Row, wider.LastColumn, wider.LastRow, wider.LastColumn)))
                lastColumn = wider.LastColumn;
            var next = new RangeRef(row, column, lastRow, lastColumn);
            if (next == area)
                return area;
            area = next;
        }
    }

    /// <summary>A cell no chart shows anything of, for one that begins without data.</summary>
    static string FreeCell(Worksheet sheet) => new CellRef(Grid.Rows - 1, Grid.Columns - 1).ToString();

    /// <summary>Where a chart stands that is told no place: in the middle of a window of the usual size. Excel takes that of the user's window.</summary>
    public static (double Left, double Top) Middle(ExcelApplication excel, Worksheet sheet, double width, double height)
    {
        var corner = sheet.BoxOf(new RangeRef(sheet.View.TopLeft));
        return (corner.Item1 + Math.Max(0, (1000 - width) / 2), corner.Item2 + Math.Max(0, (520 - height) / 2));
    }
}
