using System.Xml.Linq;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx.Slicers;

// What timelines do to their filter: a period is chosen, or all dates are shown again.
public sealed partial class TimelineCache
{
    /// <summary>Whether a filter of a pivot field asks for dates, by the name files have for what it asks: dateBetween, thisYear, Q1, M12.</summary>
    internal static bool IsOfDates(string type) => type.StartsWith("date", StringComparison.Ordinal) || FilterColumns.DynamicKind(type) is { } kind && kind < DynamicFilter.AboveAverage;

    /// <summary>
    /// Shows the dates from a first to a last day in all pivot tables of the filter, both days with all their hours, and no
    /// others: a filter the reports had by their dates, and items hidden there one by one, are no more. Where the last day
    /// is before the first, all stays as it is, as in Excel.
    /// </summary>
    /// <exception cref="InvalidOperationException">The sheet of a pivot table is protected, or a pivot table has no records.</exception>
    public void SetRange(DateTime first, DateTime last) => SetRange(first, last, null);

    /// <param name="first">The first day.</param>
    /// <param name="last">The last day.</param>
    /// <param name="level">What the tiles stood for that were chosen; null for the largest that make up the period.</param>
    internal void SetRange(DateTime first, DateTime last, TimelineLevel? level)
    {
        (first, last) = (first.Date, last.Date);
        if (last < first)
            return;
        // The parts of a year the period is made of name it: Q1 - Q2 2024 for the first half of 2024 (measured).
        var steps = level ?? LevelOf(first, last);
        Change(table => Between(table, first, last));
        foreach (var timeline in Timelines)
            timeline.Selected(steps);
    }

    /// <summary>The filter of a pivot table that lets the dates from a first to a last day through, with all their hours; its field and its number are given it later.</summary>
    XElement Between(PivotTable table, DateTime first, DateTime last)
    {
        var main = table.Main;
        var criteria = first == last ? new XElement(main + "customFilters", Criterion(null, first))
            : new XElement(main + "customFilters", new XAttribute("and", "1"), Criterion("greaterThanOrEqual", first), Criterion("lessThanOrEqual", last));
        return new XElement(main + "filter", new XAttribute("fld", "0"), new XAttribute("type", first == last ? "dateEqual" : "dateBetween"), new XAttribute("evalOrder", "-1"),
            new XAttribute("id", "0"), new XAttribute("name", PivotMarkup.Encode(SourceName)),
            new XElement(main + "autoFilter", new XAttribute("ref", "A1"), new XElement(main + "filterColumn", new XAttribute("colId", "0"), criteria)),
            WholeDays(main));

        XElement Criterion(string? op, DateTime day)
        {
            var criterion = new XElement(main + "customFilter");
            criterion.SetAttributeValue("operator", op);
            criterion.SetAttributeValue("val", PivotMarkup.Text(DateSerial.FromDateTime(day, Workbook.Date1904)));
            return criterion;
        }
    }

    /// <summary>What Excel adds to every filter of dates, a report's own too: that it goes by days, whatever their hours.</summary>
    internal static XElement WholeDays(XNamespace main) => new(main + "extLst", new XElement(main + "ext", new XAttribute("uri", "{0605FD5F-26C8-4aeb-8148-2DB25E43C511}"),
        new XAttribute(XNamespace.Xmlns + "x15", SlicerMarkup.X15.NamespaceName), new XElement(SlicerMarkup.X15 + "pivotFilter", new XAttribute("useWholeDay", "1"))));

    /// <summary>Shows all dates again, as the button in the timelines' header does.</summary>
    /// <inheritdoc cref="SetRange(DateTime, DateTime)"/>
    public void ClearFilter()
    {
        Change(null);
        foreach (var timeline in Timelines)
            timeline.Selected(timeline.Level);
    }

    /// <summary>Gives the field another filter of dates in all tables, or none.</summary>
    /// <param name="filter">Makes the filter of a table; null for none.</param>
    void Change(Func<PivotTable, XElement>? filter)
    {
        var tables = PivotTables;
        if (tables.Count == 0)
            return;
        if (Entry is { } entry)
        {
            PivotChange.Run(Workbook, tables, null, () =>
            {
                foreach (var table in tables)
                {
                    if (filter != null && table.Choice(entry).Names.Count > 0)
                        table.Choose(entry, 1, [], except: false);
                    table.FilterDates(ModelRenewal.Join(table.Cache, entry)[0], filter?.Invoke(table));
                }
            });
            return;
        }
        var field = SlicerSync.IndexOf(tables[0].Cache.Fields, SourceName);
        if (field < 0)
            throw new InvalidOperationException($"The field of the filter {Name} is gone.");
        if (!tables[0].Cache.HasRecords)
            throw new InvalidOperationException(PivotTable.NoData);
        PivotChange.Run(Workbook, tables, null, () =>
        {
            foreach (var table in tables)
            {
                // For a period items hidden by hand are shown again; an item chosen above the table stays so (measured).
                if (filter != null && table.Definition.Fields[field].Items.Any(i => i.Hidden))
                    table.Pick(field, null);
                table.FilterDates(field, filter?.Invoke(table));
            }
        });
    }

    /// <summary>The largest steps the period chosen is made of; null without one, or for one of the calendar like this month.</summary>
    internal TimelineLevel? Steps => FilterType is "dateBetween" or "dateEqual" && Period is var (first, last) ? LevelOf(first, last) : null;

    /// <summary>The largest steps a period is made of: years, quarters, months or days.</summary>
    static TimelineLevel LevelOf(DateTime first, DateTime last)
    {
        var next = last < DateTime.MaxValue.Date ? last.AddDays(1) : last;
        foreach (var level in new[] { TimelineLevel.Years, TimelineLevel.Quarters, TimelineLevel.Months })
        {
            if (TimelineLayout.Start(first, level) == first && TimelineLayout.Start(next, level) == next)
                return level;
        }
        return TimelineLevel.Days;
    }

    /// <summary>
    /// Writes what the pivot tables filter now: the period, or the filter of the report that is none, and the years the
    /// dates reach over. An item hidden by hand, or a filter of another kind, is no filter for a timeline (measured). Where
    /// a slicer of the same field hides items, Excel's timeline shows all periods though the report keeps its filter of
    /// dates, and can no longer clear it; ours goes on to show the filter.
    /// </summary>
    internal void Renew()
    {
        var tables = PivotTables;
        if (tables.Count == 0)
            return;
        var (index, entry) = (FieldOf(tables[0]), Entry);
        if (index < 0 && entry == null)
        {
            Remove();
            return;
        }
        var root = new XElement(Root);
        if (root.Child("state") is not { } state)
            return;
        var ns = state.Name.Namespace;
        var filter = index < 0 ? null : tables[0].DateFilter(index);
        var type = (string?)filter?.Attribute("type") ?? "unknown";
        var (first, last) = Range(filter, type);
        state.SetAttributeValue("singleRangeFilterState", null);
        state.SetAttributeValue("filterType", type);
        if (filter != null && first == null)
            state.ReplaceAttributes(new[] { new XAttribute("singleRangeFilterState", "0") }.Concat(state.Attributes()).ToArray());
        state.Elements().Where(e => e.Name.LocalName is "selection" or "bounds").Remove();
        XElement Days(string name, DateTime from, DateTime to) => new(ns + name, new XAttribute("startDate", SlicerMarkup.Text(from)), new XAttribute("endDate", SlicerMarkup.Text(to)));
        var (start, end) = (entry != null ? Reach(entry) : Reach(tables[0].Cache, index)) ?? (Bounds.First, Bounds.Last.AddDays(1));
        state.AddFirst(first is { } f && last is { } l ? Days("selection", f, l) : null, Days("bounds", start, end));
        root.Children("timelinePivotFilter").ToList().ForEach(e => e.Remove());
        // Periods of days alone the state says whole; of all others it has the report's filter beside it.
        if (filter?.Child("autoFilter") is { } asked && type is not ("dateBetween" or "dateEqual"))
        {
            XNamespace main = SlicerMarkup.Main;
            state.AddAfterSelf(new XElement(ns + "timelinePivotFilter", new XAttribute("fld", index), new XAttribute("id", (string?)filter.Attribute("id") ?? "0"),
                new XElement(ns + "autoFilter", new XAttribute("ref", "A1"), asked.Elements().Select(e => In(main, e)))));
        }
        if (XNode.DeepEquals(root, Root))
            return;
        var before = (Period, FilterType);
        Workbook.Parts.Write(Part, new XDocument(root));
        if ((Period, FilterType) == before)
            return;
        foreach (var timeline in Timelines)
        {
            // A filter that is no period leaves the steps of the one before (measured).
            if (filter == null)
                timeline.Selected(timeline.Level);
            else if (Steps is { } steps)
                timeline.Selected(steps);
            timeline.Reveal(chosen: true);
        }
    }

    /// <summary>What a filter asks in the names of another namespace.</summary>
    static XElement In(XNamespace main, XElement element) => new(main + element.Name.LocalName, element.Attributes().Where(a => !a.IsNamespaceDeclaration), element.Elements().Select(e => In(main, e)));

    /// <summary>The first and the last day a filter lets through, as the state has them: the day after the last for periods of the calendar; none for a filter that is no period.</summary>
    (DateTime? First, DateTime? Last) Range(XElement? filter, string type)
    {
        DateTime? Day(double? serial) => serial is { } s ? DateSerial.ToDateTime(Math.Floor(s), Workbook.Date1904) : null;
        if (filter == null)
            return (null, null);
        if (type is "dateBetween" or "dateEqual")
        {
            var values = filter.Descendants().Where(e => e.Name.LocalName == "customFilter").Select(e => Day(PivotMarkup.Double(e, "val"))).ToList();
            return values.Count > 0 && values[0] is { } first && values[^1] is { } last ? (first, last) : (null, null);
        }
        if (FilterColumns.DynamicKind(type) is not { } kind || kind >= DynamicFilter.Quarter1)
            return (null, null);
        var (from, to) = FilterColumns.Period(Workbook, kind);
        return (Day(from), Day(to));
    }

    /// <summary>Whether a field holds dates and nothing else but blanks, so that a timeline can show it.</summary>
    internal static bool HasDates(PivotCache cache, int field)
    {
        if (!cache.HasRecords)
            return false;
        var (records, items, any) = (cache.Records, cache.Fields[field].Items, false);
        for (var r = 0; r < records.Count; r++)
        {
            var kind = records.Value(r, field, items).Kind;
            if (kind is not (PivotValueKind.Date or PivotValueKind.Missing))
                return false;
            any |= kind == PivotValueKind.Date;
        }
        return any;
    }

    /// <summary>The same of a column of the data model.</summary>
    (DateTime Start, DateTime End)? Reach(ModelEntry entry)
    {
        var (min, max) = (double.MaxValue, double.MinValue);
        foreach (var member in PivotTable.Members(Workbook, entry, 1))
        {
            if (member.Value.Kind == Model.ModelValue.DateKind)
                (min, max) = (Math.Min(min, member.Value.Number), Math.Max(max, member.Value.Number));
        }
        return max >= min && DateSerial.ToDateTime(min) is { } first && DateSerial.ToDateTime(max) is { Year: < 9999 } last ? (new DateTime(first.Year, 1, 1), new DateTime(last.Year + 1, 1, 1)) : null;
    }

    /// <summary>The first day of the first year with a date, and the first after the last year; null where the field has none.</summary>
    static (DateTime Start, DateTime End)? Reach(PivotCache cache, int field)
    {
        if (!cache.HasRecords)
            return null;
        var records = cache.Records;
        var items = cache.Fields[field].Items;
        var (min, max) = (double.MaxValue, double.MinValue);
        for (var r = 0; r < records.Count; r++)
        {
            if (records.Value(r, field, items) is { Kind: PivotValueKind.Date } value)
                (min, max) = (Math.Min(min, value.Number), Math.Max(max, value.Number));
        }
        return DateSerial.ToDateTime(min, cache.Workbook.Date1904) is { } first && DateSerial.ToDateTime(max, cache.Workbook.Date1904) is { Year: < 9999 } last && max >= min
            ? (new DateTime(first.Year, 1, 1), new DateTime(last.Year + 1, 1, 1)) : null;
    }
}
