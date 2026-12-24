using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Model.Mdx;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// The columns the model gets where a pivot table groups a column of dates (measured: make 56 and the models Excel writes): each period is a
/// calculated column of the table the dates are in, "Day (Year)", months and days with a hidden one they are sorted by.
/// </summary>
static class ModelDates
{
    /// <summary>What the workbook calls the kinds of these columns (x16:calculatedTimeColumn), in the order it lists them in.</summary>
    public static readonly string[] Kinds = ["years", "quarters", "monthsindex", "months", "daysindex", "days", "hours", "minutes", "seconds"];

    /// <summary>
    /// The columns for a period of a column of dates, as Excel adds them, one that others are sorted by first. Measured in German Excel: Day (Jahr),
    /// Day (Quartal) with "Quartal1", Day (Monatsindex) and Day (Monat), Day (Tagesindex) and Day (Tag), Day (Stunde), Day (Minute), Day (Sekunde);
    /// the English names are those known of English Excel, not measured.
    /// </summary>
    static (string Kind, string Name, string Formula)[] Columns(PivotWords words, string dates, PivotGroupBy period)
    {
        var day = Cube.Bracket(dates);
        string Name(string of) => $"{dates} ({of})";
        var name = Name(words.ModelPeriods[PivotGroupBy.Years - period]);
        return period switch
        {
            PivotGroupBy.Years => [("years", name, $"FORMAT({day}, \"yyyy\")")],
            PivotGroupBy.Quarters => [("quarters", name, $"CONCATENATE(\"{words.ModelQuarter}\", INT((MONTH({day}) + 2) / 3))")],
            PivotGroupBy.Months => [("monthsindex", Name(words.ModelMonthIndex), $"MONTH({day})"), ("months", name, $"FORMAT({day}, \"MMM\")")],
            PivotGroupBy.Days => [("daysindex", Name(words.ModelDayIndex), $"1. *({day}-DATE(YEAR({day}), 1, 1))"), ("days", name, $"FORMAT({day}, \"{words.ModelDay}\")")],
            PivotGroupBy.Hours => [("hours", name, $"FORMAT({day}, \"H\")")],
            PivotGroupBy.Minutes => [("minutes", name, $"FORMAT({day}, \"mm\")")],
            _ => [("seconds", name, $"FORMAT({day}, \"s\")")],
        };
    }

    /// <summary>The columns that group a column of dates.</summary>
    public static List<ModelColumn> Known(ModelColumn dates) => [.. dates.Table.Columns.Where(c => c.Grouping?.Dates == dates)];

    /// <summary>
    /// Has the model tell the periods of a column of dates: takes the columns that are there, adds the others behind the table's. Those of periods
    /// that are not asked for stay, but are no longer chosen.
    /// </summary>
    /// <returns>For each period, the longest first, the column that tells it.</returns>
    public static List<ModelColumn> Add(Workbook book, ModelColumn dates, IEnumerable<PivotGroupBy> periods)
    {
        var (table, known, made, asked) = (dates.Table, Known(dates), new List<ModelColumn>(), new HashSet<string>());
        foreach (var period in periods.Distinct().OrderDescending())
        {
            ModelColumn? by = null;
            foreach (var (kind, name, formula) in Columns(PivotWords.For(book.Culture), dates.Name, period))
            {
                asked.Add(kind);
                var column = known.Find(c => c.Grouping!.Value.Kind == kind);
                if (column == null)
                {
                    column = table.AddColumn(name, formula);
                    // The days of two years, or those with times, have more than one number for a text; Excel sorts by the first.
                    column.sortBy = by;
                    column.Hidden = kind.EndsWith("index", StringComparison.Ordinal);
                }
                column.Grouping = (dates, kind, true);
                by = column;
            }
            made.Add(by!);
        }
        foreach (var column in known.Where(c => !asked.Contains(c.Grouping!.Value.Kind)))
            column.Grouping = (dates, column.Grouping!.Value.Kind, false);
        return made;
    }
}

public sealed partial class PivotField
{
    const string OnModel = "In a PivotTable report on the data model dates are grouped by whole periods alone.";

    /// <summary>The column of dates the field shows, or groups; null where it is none.</summary>
    ModelColumn? ModelDays => Meaning is { Entry: { IsMeasure: false, IsMade: false } entry } && entry.Hierarchy!.Levels[1].Column!.Model is { } column
        ? column.Grouping?.Dates ?? (column.Type == ModelType.Date ? column : null) : null;

    /// <summary>
    /// Groups a column of dates of the model: the model gets a column for each period, which stand outside the dates in the table, those of the
    /// shortest period closed. Where another field stands inside the dates these leave the table instead. Periods it was grouped by before leave
    /// the table, not the model (measured: make 56).
    /// </summary>
    internal IReadOnlyList<PivotField> GroupModelDates(PivotGroupBy[] by, bool automatic = false)
    {
        var (book, table) = (Table.Workbook, Table);
        if (ModelDays is not { } dates || Orientation is not (PivotAxis.Row or PivotAxis.Column))
            throw new InvalidOperationException(NoGroup);
        // The dates stay inside the periods where the table shows them and nothing else stands inside them.
        var groups = ModelDates.Known(dates).Append(dates).ToList();
        var inside = (Orientation == PivotAxis.Row ? table.RowFields : table.ColumnFields).Where(f => !f.IsValues).Select(f => f.Meaning?.Entry.Hierarchy?.Levels[1].Column!.Model).ToList();
        var alone = automatic || !inside.Contains(dates) || inside.Skip(inside.FindLastIndex(groups.Contains!) + 1).Any();
        var before = book.Model.Take(null);
        List<ModelEntry> made = [];
        try
        {
            table.Change(() =>
            {
                var fields = ModelFields.Of(book);
                var axis = Orientation;
                var place = Position;
                foreach (var entry in ModelDates.Known(dates).Select(fields.Of))
                {
                    if (table.Fields.FirstOrDefault(f => f.SourceName == entry.Field(1)) is { Orientation: PivotAxis.Row or PivotAxis.Column } shown)
                    {
                        place = Math.Min(place, shown.Position);
                        table.PlaceEntry(entry, PivotAxis.None);
                    }
                }
                var columns = ModelDates.Add(book, dates, by);
                fields = ModelFields.Of(book);
                var days = fields.Of(dates);
                table.PlaceEntry(days, alone ? PivotAxis.None : axis, alone ? 0 : place);
                made = [.. columns.Select(fields.Of)];
                // The fields are made from the shortest period to the longest, each outside of the last.
                foreach (var entry in Enumerable.Reverse(made))
                    table.PlaceEntry(entry, axis, place);
                // All are open first, by which the table lists the members of those that will be closed (measured: "grouped anew").
                for (var i = 0; i < made.Count; i++)
                    Close(i, false);
                ModelRenewal.Run([table]);
                // The shortest of the periods shows nothing of the dates; of those Excel takes by itself the ones with several items are closed.
                for (var i = 0; i < made.Count; i++)
                    Close(i, automatic ? i < made.Count - 1 && columns[i].Data.Distinct.ToArray().Count(v => !v.IsBlank) > 1 : !alone && i == made.Count - 1);

                void Close(int i, bool closed)
                {
                    var element = table.FieldElement(ModelRenewal.Join(table.Cache, made[i])[0]);
                    element.SetAttributeValue("dataSourceSort", "1");
                    element.SetAttributeValue("defaultAttributeDrillState", closed ? null : "1");
                    foreach (var item in element.Element(table.Main + "items")?.Elements() ?? [])
                        item.SetAttributeValue("e", closed && item.Attribute("t") == null ? "0" : null);
                    table.Changed();
                }
            });
        }
        catch
        {
            book.Model.Restore(before);
            throw;
        }
        return [.. made.Select(e => table.Fields.First(f => f.SourceName == e.Field(1)))];
    }

    /// <summary>Takes the columns that group a column of dates out of the model, with all the table shows of them; the dates stand in their place.</summary>
    void UngroupModelDates()
    {
        var (book, table) = (Table.Workbook, Table);
        if (ModelDays is not { } dates || ModelDates.Known(dates) is not { Count: > 0 } known)
            throw new InvalidOperationException(NoGroup);
        var before = book.Model.Take(null);
        try
        {
            table.Change(() =>
            {
                var fields = ModelFields.Of(book);
                var (axis, place) = (PivotAxis.None, int.MaxValue);
                foreach (var entry in known.Select(fields.Of))
                {
                    if (table.Fields.FirstOrDefault(f => f.SourceName == entry.Field(1)) is not { Orientation: not PivotAxis.None } shown)
                        continue;
                    (axis, place) = (shown.Orientation, Math.Min(place, shown.Position));
                    table.PlaceEntry(entry, PivotAxis.None);
                }
                foreach (var column in known)
                    dates.Table.Remove(column);
                if (axis != PivotAxis.None)
                    table.PlaceEntry(ModelFields.Of(book).Of(dates), axis, place);
                table.Changed();
            });
        }
        catch
        {
            book.Model.Restore(before);
            throw;
        }
    }
}

public sealed partial class PivotTable
{
    /// <summary>
    /// Puts a column of dates of the data model on the rows or the columns as Excel does where somebody checks it in the field list: grouped by
    /// years, quarters and months, without the dates themselves. The model gets a calculated column for each ("Day (Year)", "Day (Quarter)",
    /// "Day (Month)"), and the periods that have several items are closed.
    /// </summary>
    /// <param name="name">The column, "Orders[Day]".</param>
    /// <param name="columns">Whether they stand on the columns rather than on the rows.</param>
    /// <returns>The fields of the years, the quarters and the months.</returns>
    /// <exception cref="InvalidOperationException">The table is not on the data model, or the column has no dates.</exception>
    public IReadOnlyList<PivotField> AddDateFields(string name, bool columns = false)
    {
        if (!IsOnModel)
            throw new InvalidOperationException("The PivotTable report is not on the data model: its dates are grouped where they stand.");
        var (entry, _) = Meant(name);
        if (entry is not { IsMeasure: false, IsMade: false } || entry.Hierarchy!.Levels[1].Column!.Model!.Type != ModelType.Date)
            throw new InvalidOperationException($"The field {entry.Caption} has no dates to group.");
        var known = Fields.FirstOrDefault(f => f.SourceName == entry.Field(1))?.Orientation is PivotAxis.Row or PivotAxis.Column;
        var field = known ? Fields.First(f => f.SourceName == entry.Field(1)) : columns ? AddColumnField(name) : AddRowField(name);
        return field.GroupModelDates([PivotGroupBy.Years, PivotGroupBy.Quarters, PivotGroupBy.Months], automatic: true);
    }
}
