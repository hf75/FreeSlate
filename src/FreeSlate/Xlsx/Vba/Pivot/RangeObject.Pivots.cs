using FreeSlate.Vba;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Vba;

// What pivot tables and queries give the cells they fill, and what Group, Ungroup and ShowDetail do there (measured: questions/vba/vbaexcel3/15-joined).
sealed partial class RangeObject
{
    static partial void AddTables(VbaTypeBuilder<RangeObject> t)
    {
        t.Get("PivotTable As PivotTable", o => new PivotTableObject(PivotCellObject.TableAt(o) ?? throw ExcelErrors.CannotGet("PivotTable", "Range")));
        t.Get("PivotCell As PivotCell", o => PivotCellObject.At(o, "PivotCell"));
        t.Get("PivotField As PivotField", o => PivotCellObject.At(o, "PivotField").Field ?? throw ExcelErrors.CannotGet("PivotField", "Range"));
        t.Get("PivotItem As PivotItem", o => PivotCellObject.At(o, "PivotItem").Item ?? throw ExcelErrors.CannotGet("PivotItem", "Range"));
        t.Get("LocationInTable As XlLocationInTable", o => PivotCellObject.At(o, "LocationInTable").Location);
        // What fills a plain range; the query of a table is the table's.
        t.Get("QueryTable As QueryTable", o => o.Sheet.QueryTables.FirstOrDefault(q => q.Table == null && q.Range is { } there && o.Areas.Any(there.Intersects)) is { } found
            ? new QueryTableObject(found) : throw ExcelErrors.CannotGet("QueryTable", "Range"));
    }

    /// <summary>The pivot table the first cell is of; null for cells outside, and for whole rows and columns: those are the sheet's to group (measured).</summary>
    PivotTable? InPivot => Sheet.PivotTables.Count == 0 || Area.IsWholeRows || Area.IsWholeColumns ? null : PivotCellObject.TableAt(this);

    /// <summary>The items whose labels are among the cells, in the order of the cells; of several fields there is nothing to group.</summary>
    (PivotField Field, List<PivotItem> Items) Labels(PivotTable table, string method)
    {
        var report = new PivotReport(table);
        PivotField? field = null;
        var items = new List<PivotItem>();
        foreach (var area in Areas)
        {
            if (area.Intersect(table.TableRange) is not { } part)
                continue;
            for (var row = part.Row; row <= part.LastRow; row++)
            {
                for (var column = part.Column; column <= part.LastColumn; column++)
                {
                    if (report.Tell(new CellRef(row, column)) is not { Kind: PivotCellKind.Item, Field: >= 0 and var at, Item: >= 0 and var item })
                        continue;
                    field ??= table.Fields[at];
                    if (field.Index != at)
                        throw ExcelErrors.MethodFailed(method, "Range");
                    if (field.Items.FirstOrDefault(i => i.Place == item) is { } found && !items.Exists(i => i.CacheIndex == found.CacheIndex))
                        items.Add(found);
                }
            }
        }
        return field != null ? (field, items) : throw ExcelErrors.MethodFailed(method, "Range");
    }

    /// <summary>
    /// Group inside a pivot table: the items of several labels become a group; one label stands for its field, whose dates are put together by months and whose numbers by steps where nothing else is told.
    /// </summary>
    async ValueTask<VbaValue> GroupAsync(PivotTable table, VbaArguments a)
    {
        var (field, items) = Labels(table, "Group");
        try
        {
            var kinds = (field.CacheField is { Group: { By: not PivotGroupBy.Items, BaseField: var from } } && from >= 0 && from < table.Cache.Fields.Count ? table.Cache.Fields[from] : field.CacheField)?
                .Items.Select(i => i.Kind).Where(k => k != PivotValueKind.Missing).Distinct().ToArray() ?? [];
            if (items.Count > 1 && !a.Has(0) && !a.Has(1) && !a.Has(2) && !a.Has(3))
                field.GroupItems(null, [.. items.Select(i => i.Name)]);
            else if (kinds is [PivotValueKind.Date])
                GroupDates(field, a);
            else if (kinds is [PivotValueKind.Number])
                field.GroupNumbers(a.Has(2) ? a[2].ToDouble() : Step(field), Bound(a, 0), Bound(a, 1) is { } end && Bound(a, 0) > end ? throw ExcelErrors.MethodFailed("Group", "Range") : Bound(a, 1));
            else
                throw ExcelErrors.MethodFailed("Group", "Range");
        }
        catch (Exception e) when (e is ArgumentException or InvalidOperationException)
        {
            throw ExcelErrors.MethodFailed("Group", "Range");
        }
        Excel.Pend(Book);
        await new PivotTableObject(table).UpdatedAsync();
        return true;
    }

    /// <summary>Start or End: True and nothing at all stand for the field's own (measured).</summary>
    static double? Bound(VbaArguments a, int index) => !a.Has(index) || a[index].Kind == VbaKind.Boolean ? null : a[index].IsText ? throw ExcelErrors.MethodFailed("Group", "Range") : a[index].ToDouble();

    static void GroupDates(PivotField field, VbaArguments a)
    {
        var periods = new List<PivotGroupBy>();
        if (a.Has(3))
        {
            // Seconds, minutes, hours, days, months, quarters, years.
            if (a[3].AsArray is not { Length: 7 } chosen)
                throw ExcelErrors.MethodFailed("Group", "Range");
            for (var i = 0; i < 7; i++)
            {
                if (chosen.ElementAt(i).ToBoolean())
                    periods.Add(PivotGroupBy.Seconds + i);
            }
        }
        else
            periods.Add(PivotGroupBy.Months);
        var (start, end) = (Day(Bound(a, 0)), Day(Bound(a, 1)));
        // How many days go together counts where days are the only period.
        if (periods is [PivotGroupBy.Days] && a.Has(2) && a[2].ToInt32() is not 1 and var days)
            field.GroupDays(days, start, end);
        else
            field.GroupDates(start, end, [.. periods]);

        static DateTime? Day(double? serial) => serial is { } number ? number is >= 0 and < 2958466 ? DateTime.FromOADate(number) : throw ExcelErrors.MethodFailed("Group", "Range") : null;
    }

    /// <summary>The step Excel takes where none is told: the power of ten next to a tenth of the way from the smallest number to the largest (measured with 20 fields, from 0.5 to 1000000 wide).</summary>
    static double Step(PivotField field)
    {
        var source = field.CacheField is { Group: { By: not PivotGroupBy.Items, BaseField: var from } } && from >= 0 ? field.Table.Cache.Fields[from] : field.CacheField;
        var numbers = source?.Items.Where(i => i.Kind == PivotValueKind.Number).Select(i => i.Number).ToList() ?? [];
        var width = numbers.Count == 0 ? 0 : numbers.Max() - numbers.Min();
        return width > 0 && double.IsFinite(width) ? Math.Pow(10, Math.Round(Math.Log10(width) - 1, MidpointRounding.AwayFromZero)) : 1;
    }

    async ValueTask<VbaValue> UngroupAsync(PivotTable table)
    {
        var (field, _) = Labels(table, "Ungroup");
        try
        {
            field.Ungroup();
        }
        catch (InvalidOperationException)
        {
            throw ExcelErrors.MethodFailed("Ungroup", "Range");
        }
        Excel.Pend(Book);
        await new PivotTableObject(table).UpdatedAsync();
        return true;
    }

    /// <summary>Whether what lies inside an item is shown; only labels of items tell it (measured).</summary>
    VbaValue ShownInside(PivotTable table) =>
        new PivotReport(table).Tell(Area.First) is { Kind: PivotCellKind.Item, Field: >= 0 and var at, Item: >= 0 and var item } && table.Fields[at].Items.FirstOrDefault(i => i.Place == item) is { } found
            ? found.ShowDetail : throw ExcelErrors.CannotGet("ShowDetail", "Range");

    /// <summary>Shows or hides what lies inside an item, or the records behind a value on a sheet of their own; False for a value does nothing (measured).</summary>
    internal async ValueTask ShowInsideAsync(PivotTable table, bool shown)
    {
        var told = new PivotReport(table).Tell(Area.First);
        try
        {
            if (told is { Kind: PivotCellKind.Value })
            {
                if (!shown)
                    return;
                var front = Book.ActiveSheet;
                var made = table.ShowDetails(Area.First.ToString());
                await Excel.AddedAsync(made, front);
                return;
            }
            if (told is not { Kind: PivotCellKind.Item, Field: >= 0 and var at, Item: >= 0 and var item } || table.Fields[at].Items.FirstOrDefault(i => i.Place == item) is not { } found)
                throw ExcelErrors.CannotSet("ShowDetail", "Range");
            found.ShowDetail = shown;
        }
        catch (Exception e) when (e is ArgumentException or InvalidOperationException)
        {
            throw ExcelErrors.CannotSet("ShowDetail", "Range");
        }
        Excel.Pend(Book);
        await new PivotTableObject(table).UpdatedAsync();
    }
}
