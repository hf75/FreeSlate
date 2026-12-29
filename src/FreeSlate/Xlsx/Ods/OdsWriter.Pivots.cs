using System.Globalization;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Painting;
using FreeSlate.Xlsx.Pivot;

namespace FreeSlate.Xlsx.Ods;

// Pivot tables as Excel writes them (measured with a table of each of 38 kinds), beside them what LibreOffice has words
// of its own for and Excel passes over: captions, the compact form, repeated labels. The cells of a table are written
// with all others. As in Excel's files a table stays as cells alone that takes its records from elsewhere than cells of
// the workbook, or whose fields or items are calculated; the filters of values other than "the first ten" are lost.
sealed partial class OdsWriter
{
    void Pivots()
    {
        var begun = false;
        foreach (var table in book.PivotTables)
        {
            if (Origin(table) is not var (sheet, range))
                continue;
            if (!begun)
                body.Start("table:data-pilot-tables");
            begun = true;
            Pivot(table, sheet, range);
        }
        if (begun)
            body.End();
    }

    /// <summary>The cells a table summarizes; null for a table that stays as cells.</summary>
    static (Worksheet Sheet, RangeRef Range)? Origin(PivotTable table)
    {
        try
        {
            return table.CacheOrNull is not { SourceKind: PivotSourceKind.Range or PivotSourceKind.Table or PivotSourceKind.Name } cache || cache.CalculatedItems.Any()
                || table.DataFields.Any(d => cache.Fields[d.Definition.Field].IsCalculated) ? null : PivotSource.Find(cache);
        }
        // The records cannot be found, or the cache cannot be read.
        catch (Exception e) when (e is InvalidOperationException or InvalidDataException)
        {
            return null;
        }
    }

    void Pivot(PivotTable table, Worksheet sheet, RangeRef range)
    {
        var cache = table.Cache;
        body.Start("table:data-pilot-table").Attr("table:name", table.Name).Attr("table:target-range-address", OdsFormulaWriter.Address(table.Sheet, table.TableRange))
            .Attr("table:grand-total", (table.RowGrandTotals, table.ColumnGrandTotals) switch { (true, true) => null, (false, true) => "row", (true, false) => "column", _ => "none" })
            .Attr("table:buttons", Buttons(table)).Attr("table:show-filter-button", "false").Attr("table:drill-down-on-double-click", table.AllowDetails ? null : "false")
            .Attr("loext:show-drill-down-buttons", table.ShowButtons ? "true" : "false");
        if (table.GrandTotalCaption is { Length: > 0 } total)
        {
            foreach (var (there, which) in new[] { (table.ColumnGrandTotals, "row"), (table.RowGrandTotals, "column") })
                body.Start("tableooo:data-pilot-grand-total").Attr("table:display", there ? "true" : "false").Attr("table:orientation", which).Attr("tableooo:display-name", total).End();
        }
        body.Start("table:source-cell-range").Attr("table:name", cache is { SourceKind: PivotSourceKind.Name, SourceSheet: null } ? cache.SourceName : null)
            .Attr("table:cell-range-address", OdsFormulaWriter.Address(sheet, range)).End();
        foreach (var (fields, axis) in new[] { (table.PageFields, "page"), (table.ColumnFields, "column"), (table.RowFields, "row") })
        {
            foreach (var field in fields)
                Field(table, field, axis);
        }
        foreach (var data in table.DataFields)
        {
            Named(cache.Fields[data.Definition.Field], "data").Attr("table:function", Function(data.Function)).Attr("tableooo:display-name", data.Caption);
            Relative(table, data);
            body.End();
        }
        var shown = table.Fields.Where(f => f.Orientation != PivotAxis.None).Select(f => f.Index).ToHashSet();
        shown.UnionWith(table.DataFields.Select(d => d.Definition.Field));
        // A field of groups that is not shown is there for what groups it further.
        var asked = shown.ToHashSet();
        for (var i = 0; i < cache.Fields.Count; i++)
        {
            foreach (var field in cache.Fields.Where(f => asked.Contains(f.Index)).ToList())
                asked.Add(field.Group?.BaseField ?? field.Index);
        }
        foreach (var field in cache.Fields)
        {
            if (shown.Contains(field.Index) || field.IsCalculated || !field.IsDatabaseField && !asked.Contains(field.Index))
                continue;
            Named(field, "hidden");
            Groups(field);
            body.End();
        }
        body.End();
    }

    Xlsb.Markup Named(PivotCacheField field, string orientation) =>
        body.Start("table:data-pilot-field").Attr("table:source-field-name", field.Name).Attr("table:orientation", orientation);

    static string Function(PivotFunction function) => function switch
    {
        PivotFunction.Count => "count",
        PivotFunction.Average => "average",
        PivotFunction.Max => "max",
        PivotFunction.Min => "min",
        PivotFunction.Product => "product",
        PivotFunction.CountNumbers => "countnums",
        PivotFunction.StdDev => "stdev",
        PivotFunction.StdDevP => "stdevp",
        PivotFunction.Var => "var",
        PivotFunction.VarP => "varp",
        _ => "sum",
    };

    /// <summary>The cells that hold the names of fields: those of the filters, of the row fields and of the column fields.</summary>
    static string? Buttons(PivotTable table)
    {
        var frame = new PivotFrame(table);
        var cells = table.FilterCells.Select(f => new CellRef(f.Row, f.Column)).ToList();
        if (frame.Definition.ShowHeaders)
        {
            cells.AddRange(frame.Places.Distinct().Select(p => new CellRef(frame.Data.Row - 1, frame.Body.Column + p)));
            var columns = frame.Definition.ColumnFields;
            if (columns.Count > 0 && columns is not [-2])
            {
                var shared = frame.Field(columns[0])?.Compact ?? frame.Definition.CompactData;
                cells.AddRange(Enumerable.Range(0, shared ? 1 : columns.Count).Select(k => new CellRef(frame.Body.Row, frame.Data.Column + k)));
            }
        }
        return cells.Count == 0 ? null : string.Join(' ', cells.Where(c => c.Row >= 0).Select(c => OdsFormulaWriter.Address(table.Sheet, new RangeRef(c))));
    }

    void Field(PivotTable table, PivotField field, string axis)
    {
        if (field.IsValues)
        {
            body.Start("table:data-pilot-field").Attr("table:source-field-name", field.Caption).Attr("table:orientation", axis).Attr("table:is-data-layout-field", "true");
            body.Start("table:data-pilot-level").Attr("table:show-empty", "true").End().End();
            return;
        }
        var (own, source) = (field.Definition!, field.CacheField!);
        // An item of a filter that shows one alone; the others are not hidden by hand.
        var one = axis == "page" && table.Definition.PageFields.Find(p => p.Field == field.Index) is { Item: >= 0 and var item } && item < own.Items.Count ? item : -1;
        var names = Labels(source);
        Named(source, axis).Attr("table:function", "auto").Attr("tableooo:display-name", field.Caption == source.Name ? null : field.Caption)
            .Attr("table:selected-page", one >= 0 && (uint)own.Items[one].Index < (uint)names.Length ? names[own.Items[one].Index] : null);
        body.Start("table:data-pilot-level").Attr("table:show-empty", field.ShowAllItems ? "true" : "false").Attr("calcext:repeat-item-labels", field.RepeatLabels ? "true" : null);
        if (own.HasSubtotals)
        {
            body.Start("table:data-pilot-subtotals");
            if (own.DefaultSubtotal)
                body.Start("table:data-pilot-subtotal").Attr("table:function", "auto").End();
            foreach (var function in own.Subtotals)
                body.Start("table:data-pilot-subtotal").Attr("table:function", Function(function)).End();
            body.End();
        }
        Members(table, field, names, one);
        var top = field.Filters.FirstOrDefault(f => f is { Type: "count", DataField: not null });
        if (top != null)
        {
            body.Start("table:data-pilot-display-info").Attr("table:enabled", "true").Attr("table:data-field", Summary(top.DataField!)).Attr("table:member-count", top.First ?? "10")
                .Attr("table:display-member-mode", top.Bottom ? "from-bottom" : "from-top").End();
        }
        var data = own.SortByData >= 0 && own.SortByData < table.DataFields.Count ? table.DataFields[own.SortByData] : null;
        body.Start("table:data-pilot-sort-info").Attr("table:order", own.SortType == "descending" ? "descending" : "ascending")
            .Attr("table:sort-mode", own.SortType == "manual" ? "manual" : data != null ? "data" : "name").Attr("table:data-field", own.SortType != "manual" && data != null ? Summary(data) : null).End();
        var form = !own.Outline ? "tabular-layout" : own.SubtotalTop ? "outline-subtotals-top" : "outline-subtotals-bottom";
        body.Start("table:data-pilot-layout-info").Attr("table:layout-mode", form).Attr("loext:layout-mode", own is { Outline: true, Compact: true } ? "compact-layout" : null)
            .Attr("table:add-empty-lines", own.InsertBlankRow ? "true" : "false").End();
        body.End();
        Groups(source);
        body.End();

        string Summary(PivotDataField of) => table.Cache.Fields[of.Definition.Field].Name;
    }

    /// <summary>
    /// What the items of a field are called: as a pivot table shows them, dates in the format of their column, as
    /// LibreOffice has them; the blank one by no name.
    /// </summary>
    string[] Labels(PivotCacheField field)
    {
        var values = field.TableItems;
        var names = new string[values.Count];
        for (var i = 0; i < names.Length; i++)
            names[i] = values[i].Kind == PivotValueKind.Missing ? "" : PivotText.Label(values[i], book, values[i].Kind == PivotValueKind.Date ? field.NumberFormatId : 0);
        // A format that shows several dates alike tells none of them.
        if (names.Distinct(StringComparer.Ordinal).Count() == names.Length)
            return names;
        return [.. values.Select(v => v.Kind == PivotValueKind.Missing ? "" : PivotText.Label(v, book))];
    }

    /// <summary>
    /// The items there is something to say of: hidden ones, by hand or by a filter of labels, closed ones, those with a
    /// caption; all of them where they stand in an order of their own.
    /// </summary>
    void Members(PivotTable table, PivotField field, string[] names, int one)
    {
        var own = field.Definition!;
        var hidden = PivotLayout.HiddenItems(table, field.Index);
        var items = own.Items.Select((i, p) => (Item: i, Away: one < 0 && hidden[p])).Where(i => i.Item.Type == "data" && !i.Item.Missing && (uint)i.Item.Index < (uint)names.Length).ToList();
        var all = false;
        if (own.SortType == "manual" && field.CacheField!.Group is null or { By: PivotGroupBy.Items })
        {
            var values = items.Select(i => field.CacheField!.TableItems[i.Item.Index]).ToList();
            var sorted = PivotItemOrder.Sorted(values, book.Culture, table.SortUsingCustomLists);
            all = sorted.Where((place, i) => place != i).Any();
        }
        var begun = false;
        foreach (var (item, away) in items)
        {
            if (!all && !away && item.ShowDetail && item.Caption == null)
                continue;
            if (!begun)
                body.Start("table:data-pilot-members");
            begun = true;
            body.Start("table:data-pilot-member").Attr("table:name", names[item.Index]).Attr("tableooo:display-name", item.Caption)
                .Attr("table:display", away ? "false" : "true").Attr("table:show-details", item.ShowDetail ? "true" : "false").End();
        }
        if (begun)
            body.End();
    }

    /// <summary>What a data field's values are shown relative to; what the format has no word for is "none", as in Excel's files.</summary>
    void Relative(PivotTable table, PivotDataField data)
    {
        if (data.ShowAs == PivotShowAs.Normal)
            return;
        var kind = data.ShowAs switch
        {
            PivotShowAs.Difference => "member-difference",
            PivotShowAs.Percent => "member-percentage",
            PivotShowAs.PercentDifference => "member-percentage-difference",
            PivotShowAs.RunningTotal => "running-total",
            PivotShowAs.PercentOfRow => "row-percentage",
            PivotShowAs.PercentOfColumn => "column-percentage",
            PivotShowAs.PercentOfTotal => "total-percentage",
            PivotShowAs.Index => "index",
            _ => "none",
        };
        var (field, item) = (data.Definition.BaseField, data.Definition.BaseItem);
        var cache = table.Cache;
        var other = (uint)field < (uint)cache.Fields.Count ? cache.Fields[field] : null;
        var beside = item switch { DataDefinition.PreviousItem => "previous", DataDefinition.NextItem => "next", _ => "named" };
        var items = other == null ? [] : table.Definition.Fields[field].Items;
        var name = other != null && (uint)item < (uint)items.Count && (uint)items[item].Index < (uint)other.TableItems.Count ? Labels(other)[items[item].Index] : "";
        body.Start("table:data-pilot-field-reference").Attr("table:field-name", other?.Name ?? "").Attr("table:member-type", beside)
            .Attr("table:member-name", beside == "named" ? name : null).Attr("table:type", kind).End();
    }

    /// <summary>How a field groups its own values or those of another one; nothing for a field that does not.</summary>
    void Groups(PivotCacheField field)
    {
        if (field.Group is not { Items.Count: > 0 } group)
            return;
        var of = field.Cache.Fields[group.BaseField];
        var own = of == field;
        body.Start("table:data-pilot-groups").Attr("table:source-field-name", own ? "" : of.Name);
        if (group.By == PivotGroupBy.Items)
        {
            var (names, groups, member) = (Labels(of), Labels(field), group.Discrete);
            for (var g = 0; g < groups.Length; g++)
            {
                var members = Enumerable.Range(0, Math.Min(member.Length, names.Length)).Where(i => member[i] == g).ToList();
                // An item in no group is one of its own.
                if (members.Count == 0 || members.Count == 1 && names[members[0]] == groups[g])
                    continue;
                body.Start("table:data-pilot-group").Attr("table:name", groups[g]);
                foreach (var i in members)
                    body.Start("table:data-pilot-group-member").Attr("table:name", names[i]).End();
                body.End();
            }
        }
        else
        {
            var dates = group.By != PivotGroupBy.Range;
            string Bound(double at, bool automatic) => automatic ? "auto" : dates ? PivotValue.DateText(at, book.Date1904).Replace("T00:00:00", "", StringComparison.Ordinal) : at.ToString("R", CultureInfo.InvariantCulture);
            body.Attr(dates ? "table:date-start" : "table:start", Bound(group.Start, group.AutoStart)).Attr(dates ? "table:date-end" : "table:end", Bound(group.End, group.AutoEnd));
            // Days are the period of a step; LibreOffice wants both.
            if (group.By is PivotGroupBy.Range or PivotGroupBy.Days)
                body.Attr("table:step", group.Interval);
            if (dates)
                body.Attr("table:grouped-by", group.By.ToString().ToLowerInvariant());
        }
        body.End();
    }
}
