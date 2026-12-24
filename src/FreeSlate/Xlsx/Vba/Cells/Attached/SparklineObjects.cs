using FreeSlate.Vba;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The groups of a sheet's sparklines as macros hold them.</summary>
sealed class SheetSparks(Worksheet sheet)
{
    readonly HeldList<SparklineGroup> groups = new(sheet, s => s.SparklineGroups, (a, b) => a.Look == b.Look && Same(a, b), Same, Meet, (a, b) => a.Look == b.Look && a.Sparklines.Count == b.Sparklines.Count);

    public IReadOnlyList<Held<SparklineGroup>> All => groups.All;

    public SparklineGroup? Of(Held<SparklineGroup> group) => groups.Of(group);

    public void Change(Held<SparklineGroup> group, Func<SparklineGroup, SparklineGroup?> change) => groups.Change(group, change);

    static bool Same(SparklineGroup a, SparklineGroup b) => a.Sparklines.Count == b.Sparklines.Count && a.Sparklines.Select(s => s.Cell).SequenceEqual(b.Sparklines.Select(s => s.Cell));

    static bool Meet(SparklineGroup a, SparklineGroup b) => a.Sparklines.Any(s => b.Sparklines.Any(o => o.Cell == s.Cell));
}

/// <summary>The groups of sparklines cells of a range have, or give the cells some.</summary>
sealed class SparklineGroupsObject(RangeObject cells) : SheetPart(cells.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<SparklineGroupsObject>("SparklineGroups", t =>
    {
        t.Collection("SparklineGroup", o => o.Those.Count, (o, index) => o.Those is var groups && index.ToInt32() is >= 1 and var place && place <= groups.Count ? new SparklineGroupObject(o.Sheet, groups[place - 1]) : throw ExcelErrors.Failed());
        t.Method("Add(Type As XlSparkType, SourceData As String) As SparklineGroup", (o, a) =>
        {
            var type = SparklineGroupObject.Types.TryGet(a[0], out var kind) ? kind : throw ExcelErrors.Failed();
            if (o.cells.Areas is not [var area])
                throw ExcelErrors.Failed();
            // Where all bars are of one length, those of losses have a color of their own (measured).
            _ = o.Sheet.AddSparklines(area, SparklineGroupObject.Told(a[1].ToText()), new SparklineLook { Type = type, Negative = type == SparklineType.WinLoss });
            return new SparklineGroupObject(o.Sheet, o.Excel.SparksOf(o.Sheet).All.First(g => g.Now!.Sparklines.Any(s => s.Cell == area.First)));
        });
        t.Method("Clear", o => o.Each(area => o.Sheet.RemoveSparklines(area)));
        t.Method("ClearGroups", o => o.Each(area => o.Sheet.RemoveSparklines(area, true)));
        t.Method("Ungroup", o => o.Each(area => o.Sheet.UngroupSparklines(area)));
        // The one whose look they all get then may lie elsewhere.
        t.Method("Group(Location As Range)", (o, a) => o.Each(area => o.Sheet.GroupSparklines(area, a.Range(0).Area.First)));
        t.Inherits(Shared);
    });

    readonly RangeObject cells = cells;

    List<Held<SparklineGroup>> Those
    {
        get
        {
            var areas = cells.Areas;
            return [.. Excel.SparksOf(Sheet).All.Where(g => g.Now!.Sparklines.Any(s => areas.Any(a => a.Contains(s.Cell.Row, s.Cell.Column))))];
        }
    }

    void Each(Action<RangeRef> change)
    {
        foreach (var area in cells.Areas)
            change(area);
    }

    public override VbaType Type => Described;

    public override object Identity => (OriginSheet, "SparklineGroups", cells.Identity);

    public override VbaObject? Parent => cells;
}

/// <summary>Sparklines that share a look.</summary>
sealed class SparklineGroupObject(Worksheet sheet, Held<SparklineGroup> group) : SheetPart(sheet)
{
    public static readonly Choices<SparklineType> Types = new((SparklineType.Line, 1), (SparklineType.Column, 2), (SparklineType.WinLoss, 3));

    public static readonly VbaType Described = VbaType.Of<SparklineGroupObject>("SparklineGroup", t =>
    {
        // The library names no default member: group(1) is no call (measured).
        t.Get("Count As Long", o => o.Now.Sparklines.Count);
        t.Get("Item(Index) As Sparkline", (o, a) => o.At(a[0].ToInt32()));
        t.Each(o => Enumerable.Range(1, o.Now.Sparklines.Count).Select(i => (VbaValue)o.At(i)).ToArray());
        t.Get("Location As Range", o => o.Place);
        t.Set("Location As Range", (o, _, value) => o.Put((value.As<RangeObject>() ?? throw ExcelErrors.Mismatch()).Areas, null));
        t.Property("SourceData As String", o => o.Source, (o, value) => o.Put(null, value.ToText()));
        t.Method("Modify(Location As Range, SourceData As String)", (o, a) => o.Put(a.Range(0).Areas, a[1].ToText()));
        t.Method("ModifyLocation(Location As Range)", (o, a) => o.Put(a.Range(0).Areas, null));
        t.Method("ModifySourceData(SourceData As String)", (o, a) => o.Put(null, a[0].ToText()));
        t.Property("DateRange As String", o => o.Look.Dates is { } dates ? RangeSparklines.Together(o.Sheet, [new Sparkline(default, dates)], o.Book.Culture.ListSeparator)! : throw ExcelErrors.Failed(), (o, value) => o.Date(value.ToText()));
        t.Method("ModifyDateRange(DateRange As String)", (o, a) => o.Date(a[0].ToText()));
        t.Method("Delete", o =>
        {
            foreach (var spark in o.Now.Sparklines)
                o.Sheet.RemoveSparklines(new RangeRef(spark.Cell));
        });
        t.Property("Type As XlSparkType", o => Types.Of(o.Look.Type), (o, value) => o.Look = o.Look with { Type = Types.TryGet(value, out var type) ? type : throw ExcelErrors.Failed() });
        t.Property("DisplayBlanksAs As XlDisplayBlanksAs", o => (int)o.Look.Blanks + 1, (o, value) => o.Look = o.Look with { Blanks = value.ToInt32() is >= 1 and <= 3 and var blanks ? (SparklineBlanks)(blanks - 1) : throw ExcelErrors.Failed() });
        t.Property("DisplayHidden As Boolean", o => o.Look.ShowHidden, (o, value) => o.Look = o.Look with { ShowHidden = value.ToBoolean() });
        t.Property("LineWeight", o => o.Look.LineWeight, (o, value) => o.Look = o.Look with { LineWeight = value.ToDouble() is >= 0 and <= 1584 and var weight ? weight : throw ExcelErrors.Failed() });
        t.Property("PlotBy As XlSparklineRowCol", o => o.PlotBy, (o, value) => o.Turn(value.ToInt32()));
        t.Get("SeriesColor As FormatColor", o => o.Color(o, l => l.Color, (l, color) => l with { Color = color }));
        t.Get("Points As SparkPoints", o => new SparkPointsObject(o));
        t.Get("Axes As SparkAxes", o => new SparkAxesObject(o));
        t.Inherits(Shared);
    });

    /// <exception cref="VbaException">Error 424: the group is gone.</exception>
    SparklineGroup Now => Excel.SparksOf(Sheet).Of(group) ?? throw ExcelErrors.Deleted();

    public SparklineLook Look
    {
        get => Now.Look;
        set => Excel.SparksOf(Sheet).Change(group, now =>
        {
            Sheet.SetSparklineLook(new RangeRef(now.Sparklines[0].Cell), value);
            return now with { Look = value };
        });
    }

    /// <summary>A color of the look as an object.</summary>
    internal FormatColorObject Color(VbaObject owner, Func<SparklineLook, StyleColor?> of, Func<SparklineLook, StyleColor, SparklineLook> with) =>
        new(owner, Book, () => of(Look) ?? StyleColor.Automatic, color => Look = with(Look, color));

    /// <summary>The cells the sparklines stand in: one area where they lie side by side, else each on its own (measured: $G$1,$G$3,$G$4).</summary>
    RangeObject Place
    {
        get
        {
            var areas = new List<RangeRef>();
            foreach (var spark in Now.Sparklines)
                AreaLists.Add(areas, new RangeRef(spark.Cell));
            return new RangeObject(Sheet, areas.Count == 1 ? areas : [.. Now.Sparklines.Select(s => new RangeRef(s.Cell))]);
        }
    }

    VbaValue Source => RangeSparklines.Together(Sheet, Now.Sparklines, Book.Culture.ListSeparator) ?? throw ExcelErrors.Failed();

    VbaValue At(int index) => index >= 1 && index <= Now.Sparklines.Count ? new SparklineObject(this, Now.Sparklines[index - 1].Cell) : throw ExcelErrors.Failed();

    /// <summary>A text a macro names cells by: an equals sign before it counts for nothing.</summary>
    public static string Told(string source) => source.StartsWith('=') ? source[1..] : source;

    /// <summary>Draws the group in other cells, or from other values, or both; it looks as before.</summary>
    void Put(IReadOnlyList<RangeRef>? cells, string? source)
    {
        var from = source == null ? Source.ToText() : Told(source);
        if ((cells ?? Place.Areas) is not [var to] || to is { Rows: > 1, Columns: > 1 } || Excel.CellsOf(Sheet, from) is not { Areas: [var data] } || data.Rows != to.Count && data.Columns != to.Count)
            throw ExcelErrors.Failed();
        Excel.SparksOf(Sheet).Change(group, now =>
        {
            foreach (var spark in now.Sparklines)
                Sheet.RemoveSparklines(new RangeRef(spark.Cell));
            return Sheet.AddSparklines(to, from, now.Look);
        });
    }

    void Date(string cells) => Look = Look with { Dates = cells.Length == 0 ? null : Told(cells) };

    /// <summary>Whether the sparklines draw the rows of their data (1) or its columns (2) where there are as many of the one as of the other, else 0 (measured for others than square ones).</summary>
    int PlotBy => Square() is { } data ? Excel.CellsOf(Sheet, Now.Sparklines[0].Source!)!.Area.Rows == 1 || data.Rows == 1 ? 1 : 2 : 0;

    RangeRef? Square() => Excel.CellsOf(Sheet, Source.ToText()) is { Areas: [var data] } && data.Rows == data.Columns && data.Rows == Now.Sparklines.Count ? data : null;

    void Turn(int by)
    {
        if (by is not (1 or 2) || Square() is not { } data)
            throw ExcelErrors.Failed();
        var from = Excel.CellsOf(Sheet, Source.ToText())!.Sheet;
        Excel.SparksOf(Sheet).Change(group, now =>
        {
            for (var i = 0; i < now.Sparklines.Count; i++)
            {
                var piece = by == 1 ? data with { Row = data.Row + i, LastRow = data.Row + i } : data with { Column = data.Column + i, LastColumn = data.Column + i };
                Sheet.SetSparklineSource(now.Sparklines[i].Cell, Culture.EnUS.SheetName(from.Name) + "!" + piece.Address(false, false));
            }
            return Sheet.SparklineGroup(now.Sparklines[0].Cell.Row, now.Sparklines[0].Cell.Column);
        });
    }

    public override VbaType Type => Described;

    public override object Identity => group;

    public override VbaObject? Parent => new SparklineGroupsObject(Place);
}

/// <summary>A sparkline of a group.</summary>
sealed class SparklineObject(SparklineGroupObject group, CellRef cell) : SheetPart(group.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<SparklineObject>("Sparkline", t =>
    {
        t.Get("Location As Range", o => new RangeObject(o.Sheet, new RangeRef(o.cell)));
        t.Set("Location As Range", (o, _, value) => o.Move(value.As<RangeObject>() ?? throw ExcelErrors.Mismatch()));
        t.Method("ModifyLocation(Range As Range)", (o, a) => o.Move(a.Range(0)));
        t.Property("SourceData As String", o => RangeSparklines.Together(o.Sheet, [o.Now], o.Book.Culture.ListSeparator) ?? throw ExcelErrors.Failed(), (o, value) => o.Sheet.SetSparklineSource(o.cell, SparklineGroupObject.Told(value.ToText())));
        t.Method("ModifySourceData(Formula As String)", (o, a) => o.Sheet.SetSparklineSource(o.cell, SparklineGroupObject.Told(a[0].ToText())));
        t.Inherits(Shared);
    });

    CellRef cell = cell;

    Sparkline Now => Sheet.SparklineGroups.SelectMany(g => g.Sparklines).FirstOrDefault(s => s.Cell == cell) is { Source: not null } one ? one : throw ExcelErrors.Deleted();

    void Move(RangeObject to)
    {
        if (to.Sheet != Sheet || to.Areas is not [{ IsSingleCell: true } place])
            throw ExcelErrors.Failed();
        Sheet.MoveSparkline(cell, place.First);
        cell = place.First;
    }

    public override VbaType Type => Described;

    public override object Identity => (OriginSheet, "Sparkline", cell);

    public override VbaObject? Parent => group;
}

/// <summary>The values a group's sparklines point out.</summary>
sealed class SparkPointsObject(SparklineGroupObject group) : SheetPart(group.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<SparkPointsObject>("SparkPoints", t =>
    {
        t.Get("Negative As SparkColor", o => new SparkColorObject(o, o.Group, l => l.Negative, (l, on) => l with { Negative = on }, l => l.NegativeColor, (l, color) => l with { NegativeColor = color }));
        t.Get("Markers As SparkColor", o => new SparkColorObject(o, o.Group, l => l.Markers, (l, on) => l with { Markers = on }, l => l.MarkerColor, (l, color) => l with { MarkerColor = color }));
        t.Get("Highpoint As SparkColor", o => new SparkColorObject(o, o.Group, l => l.High, (l, on) => l with { High = on }, l => l.HighColor, (l, color) => l with { HighColor = color }));
        t.Get("Lowpoint As SparkColor", o => new SparkColorObject(o, o.Group, l => l.Low, (l, on) => l with { Low = on }, l => l.LowColor, (l, color) => l with { LowColor = color }));
        t.Get("Firstpoint As SparkColor", o => new SparkColorObject(o, o.Group, l => l.First, (l, on) => l with { First = on }, l => l.FirstColor, (l, color) => l with { FirstColor = color }));
        t.Get("Lastpoint As SparkColor", o => new SparkColorObject(o, o.Group, l => l.Last, (l, on) => l with { Last = on }, l => l.LastColor, (l, color) => l with { LastColor = color }));
        t.Inherits(Shared);
    });

    SparklineGroupObject Group => group;

    public override VbaType Type => Described;

    public override VbaObject? Parent => group;
}

/// <summary>Whether something of sparklines is drawn, and its color.</summary>
sealed class SparkColorObject(VbaObject owner, SparklineGroupObject group, Func<SparklineLook, bool> of, Func<SparklineLook, bool, SparklineLook> with,
    Func<SparklineLook, StyleColor?> color, Func<SparklineLook, StyleColor, SparklineLook> colored) : SheetPart(group.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<SparkColorObject>("SparkColor", t =>
    {
        t.Property("Visible As Boolean", o => o.Of(o.Group.Look), (o, value) => o.Group.Look = o.With(o.Group.Look, value.ToBoolean()));
        t.Get("Color As FormatColor", o => o.Paint());
        t.Inherits(Shared);
    });

    SparklineGroupObject Group => group;
    Func<SparklineLook, bool> Of => of;
    Func<SparklineLook, bool, SparklineLook> With => with;

    FormatColorObject Paint() => group.Color(this, color, colored);

    public override VbaType Type => Described;

    public override VbaObject? Parent => owner;
}

/// <summary>The axes of a group's sparklines.</summary>
sealed class SparkAxesObject(SparklineGroupObject group) : SheetPart(group.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<SparkAxesObject>("SparkAxes", t =>
    {
        t.Get("Horizontal As SparkHorizontalAxis", o => new SparkHorizontalAxisObject(o, o.Group));
        t.Get("Vertical As SparkVerticalAxis", o => new SparkVerticalAxisObject(o, o.Group));
        t.Inherits(Shared);
    });

    SparklineGroupObject Group => group;

    public override VbaType Type => Described;

    public override VbaObject? Parent => group;
}

/// <summary>The axis the values stand along.</summary>
sealed class SparkHorizontalAxisObject(SparkAxesObject axes, SparklineGroupObject group) : SheetPart(group.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<SparkHorizontalAxisObject>("SparkHorizontalAxis", t =>
    {
        t.Get("Axis As SparkColor", o => new SparkColorObject(o, o.Group, l => l.Axis, (l, on) => l with { Axis = on }, l => l.AxisColor, (l, color) => l with { AxisColor = color }));
        t.Get("IsDateAxis As Boolean", o => o.Group.Look.Dates != null);
        t.Property("RightToLeftPlotOrder As Boolean", o => o.Group.Look.RightToLeft, (o, value) => o.Group.Look = o.Group.Look with { RightToLeft = value.ToBoolean() });
        t.Inherits(Shared);
    });

    SparklineGroupObject Group => group;

    public override VbaType Type => Described;

    public override VbaObject? Parent => axes;
}

/// <summary>The axis the values are measured by.</summary>
sealed class SparkVerticalAxisObject(SparkAxesObject axes, SparklineGroupObject group) : SheetPart(group.Sheet)
{
    static readonly Choices<SparklineScale> Scales = new((SparklineScale.Group, 1), (SparklineScale.Own, 2), (SparklineScale.Custom, 3));

    public static readonly VbaType Described = VbaType.Of<SparkVerticalAxisObject>("SparkVerticalAxis", t =>
    {
        t.Property("MinScaleType As XlSparkScale", o => Scales.Of(o.Group.Look.Min.Scale), (o, value) => o.Group.Look = o.Group.Look with { Min = Scaled(o.Group.Look.Min, value) });
        t.Property("MaxScaleType As XlSparkScale", o => Scales.Of(o.Group.Look.Max.Scale), (o, value) => o.Group.Look = o.Group.Look with { Max = Scaled(o.Group.Look.Max, value) });
        // The value alone does not say that it counts (measured).
        t.Property("CustomMinScaleValue", o => o.Group.Look.Min.Value, (o, value) => o.Group.Look = o.Group.Look with { Min = o.Group.Look.Min with { Value = value.ToDouble() } });
        t.Property("CustomMaxScaleValue", o => o.Group.Look.Max.Value, (o, value) => o.Group.Look = o.Group.Look with { Max = o.Group.Look.Max with { Value = value.ToDouble() } });
        t.Inherits(Shared);
    });

    static SparklineBound Scaled(SparklineBound now, VbaValue type) => Scales.TryGet(type, out var scale) ? now with { Scale = scale } : throw ExcelErrors.Failed();

    SparklineGroupObject Group => group;

    public override VbaType Type => Described;

    public override VbaObject? Parent => axes;
}
