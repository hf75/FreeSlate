using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// The query in MDX a pivot table on the data model asks, as Excel writes it (measured: make 41, PivotTable.MDX of its tables): the hierarchies on
/// the rows and the columns with their totals, what is filtered as selections the query is asked of.
/// </summary>
static class ModelQuery
{
    const string Properties = " DIMENSION PROPERTIES PARENT_UNIQUE_NAME,MEMBER_VALUE,HIERARCHY_UNIQUE_NAME";
    const string Calculated = "INCLUDE_CALC_MEMBERS";

    /// <param name="view">What the table shows.</param>
    /// <param name="whole">Whether the query is for the engine itself: with the totals in it that values are shown as shares of, and a set for a table with nothing but a value.</param>
    public static string Text(ModelView view, bool whole = false)
    {
        var several = view.Data.Count > 1;
        var (columns, rows) = (Axis(view, view.Columns, view.Definition.ColumnGrandTotals || whole), Axis(view, view.Rows, view.Definition.RowGrandTotals || whole));
        // Excel's session knows the sets by their names; asked by the engine the query says what they are.
        var text = new StringBuilder(whole ? ModelSet.With(view.Rows.Concat(view.Columns).Select(p => p.Entry?.Set).OfType<ModelSet>()) : "").Append("SELECT ");
        if (columns == null && rows == null && whole)
            columns = $"{{{(view.Data.Count > 0 ? view.Data[0].Unique : "[Measures].[__No measures defined]")}}}";
        if (columns != null)
            text.Append(columns).Append(Properties).Append(" ON COLUMNS ");
        if (rows != null)
        {
            // With nothing on the columns the rows take their place.
            if (columns != null)
                text.Append(", ");
            text.Append(rows).Append(Properties).Append(columns != null ? " ON ROWS " : " ON COLUMNS ");
        }
        text.Append(" FROM ").Append(From(view));
        // Filters above the table with one member each, and the measure where there is a single one.
        var where = view.Pages.Where(p => !p.Several).Select(p => p.Page).ToList();
        if (view.Data.Count == 1 && (columns != null && rows != null || view.Rows.Concat(view.Columns).Any(p => p.Entry != null) || !whole))
            where.Add(view.Data[0].Unique);
        if (where.Count > 0)
            text.Append(" WHERE (").AppendJoin(',', where).Append(')');
        return text.Append(" CELL PROPERTIES VALUE, FORMAT_STRING, LANGUAGE, BACK_COLOR, FORE_COLOR, FONT_FLAGS").ToString();
    }

    /// <summary>The set of an axis; null for one nothing stands on.</summary>
    static string? Axis(ModelView view, List<ModelView.Part> parts, bool total)
    {
        var hierarchies = parts.Where(p => p.Entry != null && p.Levels.Length > 0).ToList();
        var values = parts.Exists(p => p.Entry == null) && view.Data.Count > 1 ? "{" + string.Join(',', view.Data.Select(d => d.Unique)) + "}" : null;
        if (hierarchies.Count == 0)
            return values;
        string set;
        if (hierarchies.Count > 1 && hierarchies.TrueForAll(h => !h.Entry!.IsMade))
        {
            var first = hierarchies[0].Entry!;
            set = $"CrossJoin({{{(total ? first.All + "," : "")}{first.Field(1)}.AllMembers}}, {{({string.Join(',', hierarchies.Skip(1).Select(h => h.Entry!.All))})}})";
            for (var i = 1; i < hierarchies.Count; i++)
            {
                var around = hierarchies[i - 1];
                if (around.AllClosed)
                    break;
                var opened = around.ClosedAtFirst ? "{" + string.Join(", ", around.Open[0]) + "}" : around.Closed[0].Count > 0 ? "{-{" + string.Join(", ", around.Closed[0]) + "}}" : around.Entry!.Field(1) + ".AllMembers";
                set = $"DrilldownMember({set}, {opened}, {hierarchies[i].Entry!.Unique})";
            }
            set = $"Hierarchize({set})";
        }
        else
        {
            set = string.Join(", ", hierarchies.Select(h => h.Entry!.Set?.Members ?? Members(h)));
            if (hierarchies.Count > 1)
                set = $"CrossJoin({set})";
        }
        // Values that stand before the fields come first (measured: make 57, "a set on the columns with several values").
        if (values != null)
            set = parts[0].Entry == null ? $"CrossJoin({values}, {set})" : $"CrossJoin({set}, {values})";
        // Items without data show where the table is told so.
        return (parts == view.Rows ? view.Definition.ShowEmptyRow : view.Definition.ShowEmptyColumn) ? set : "NON EMPTY " + set;
    }

    /// <summary>The members of a hierarchy that show: the total and the first level, and what is below the members that are open.</summary>
    static string Members(ModelView.Part part)
    {
        var entry = part.Entry!;
        var set = $"{{DrilldownLevel({{{entry.All}}},,,{Calculated})}}";
        for (var level = 1; level < part.Levels.Length; level++)
        {
            if (part.Opened(level))
                set = $"{{DrilldownLevel({set},{entry.Field(level)},{Calculated})}}";
        }
        for (var level = 1; level < part.Levels.Length; level++)
        {
            if (!part.Opened(level) && part.Open[level - 1].Count > 0)
                set = $"DrilldownMember({{{set}}}, {{{string.Join(", ", part.Open[level - 1])}}},,,{Calculated})";
        }
        return $"Hierarchize({set})";
    }

    /// <summary>What the query is asked of: the model, or a selection of it for each filter, those of values outside of all others.</summary>
    /// <param name="apart">The hierarchy whose filters are left out, where it is asked which of its members the others leave.</param>
    static string From(ModelView view, ModelEntry? apart = null)
    {
        var from = "[Model]";
        foreach (var part in view.Pages.Where(p => p.Several && p.Entry != apart))
        {
            if (part.Chosen.Count > 0)
                Select(part.Except ? Without(part) : $"({{{string.Join(',', part.Chosen)}}})");
        }
        foreach (var part in view.Sliced.Concat(view.Rows).Concat(view.Columns).Where(p => p.Entry != null && p.Entry != apart && p.Chosen.Count > 0))
            Select(part.Except ? Without(part) : $"({{{string.Join(", ", part.Chosen)}}})");
        foreach (var filter in view.Filters.Where(f => f.Measure == null && f.Entry != apart))
            Select(Labels(view, filter));
        // Filters of values do not count for slicers (measured with tables of records).
        foreach (var filter in view.Filters.Where(f => f.Measure != null && apart == null))
            Select(Values(view, filter), $" WHERE ({filter.Measure!.Unique})");
        return from;

        void Select(string? set, string where = "")
        {
            if (set != null)
                from = $"(SELECT {set} ON COLUMNS  FROM {from}{where})";
        }
    }

    /// <summary>
    /// The query for the members of a level that have any of the table's values under its filters of other hierarchies, as slicers tell them from the
    /// others (measured: NonEmpty([Products].[Color].[Color].AllMembers, {[Measures].[Total]})); null for a table without values.
    /// </summary>
    public static string? WithData(ModelView view, ModelEntry entry, int level)
    {
        if (view.Data.Count == 0)
            return null;
        var where = view.Pages.Where(p => !p.Several && p.Entry != entry).Select(p => p.Page).ToList();
        return $"SELECT NonEmpty({entry.Field(level)}.AllMembers, {{{string.Join(',', view.Data.Select(d => d.Unique))}}}) ON COLUMNS FROM {From(view, entry)}" + (where.Count > 0 ? $" WHERE ({string.Join(',', where)})" : "");
    }

    static string Without(ModelView.Part part)
    {
        var all = part.Entry!.Field(1) + ".AllMembers";
        return $"(Intersect(Except({{{all}}}, {{{string.Join(", ", part.Chosen)}}}), {all}))";
    }

    static string Quoted(string text) => "\"" + text.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"";

    /// <summary>
    /// The dates of a period: one that moves with the day has its first day and the one after it (measured on 2026-12-24: this week from
    /// CDate("2026-12-20") to before CDate("2026-12-27"), the year to date from CDate("2026-01-01") to before CDate("2026-12-25")), a quarter or a
    /// month of any year asks the month (measured: (Month(…)>=4 AND Month(…)&lt;=6), (Month(…)=2)).
    /// </summary>
    static string Period(ModelView view, string value, DynamicFilter kind)
    {
        if (kind >= DynamicFilter.January)
            return $"(Month({value})={Number(kind - DynamicFilter.January + 1)})";
        if (kind >= DynamicFilter.Quarter1)
            return $"(Month({value})>={Number((kind - DynamicFilter.Quarter1) * 3 + 1)} AND Month({value})<={Number((kind - DynamicFilter.Quarter1) * 3 + 3)})";
        var (from, to) = FilterColumns.Period(view.Book, kind);
        return $"({value}>=CDate(\"{Day(from + Shift(view))}\") AND {value}<CDate(\"{Day(to + Shift(view))}\"))";

        static string Number(int number) => number.ToString(CultureInfo.InvariantCulture);
    }

    /// <summary>The model counts its days from 1900 in every workbook.</summary>
    static int Shift(ModelView view) => view.Book.Date1904 ? 1462 : 0;

    /// <summary>The members of a level whose labels or dates a condition holds for.</summary>
    static string? Labels(ModelView view, ModelView.Filter filter)
    {
        var (entry, type, first, second) = (filter.Entry, filter.Definition.Type, filter.Definition.Text1 ?? "", filter.Definition.Text2 ?? "");
        var current = entry.Unique + ".CurrentMember";
        if (type.StartsWith("caption", StringComparison.Ordinal))
        {
            var caption = current + ".member_caption";
            var (text, length) = (Quoted(first), first.Length.ToString(CultureInfo.InvariantCulture));
            var condition = type["caption".Length..] switch
            {
                "Equal" => $"({caption}={text})",
                "NotEqual" => $"({caption}<>{text})",
                "BeginsWith" => $"(Left({caption},{length})={text})",
                "NotBeginsWith" => $"(Left({caption},{length})<>{text})",
                "EndsWith" => $"(Right({caption},{length})={text})",
                "NotEndsWith" => $"(Right({caption},{length})<>{text})",
                "Contains" => $"(InStr(1,{caption},{text})>0)",
                "NotContains" => $"(InStr(1,{caption},{text})=0)",
                "GreaterThan" => $"({caption}>{text})",
                "GreaterThanOrEqual" => $"({caption}>={text})",
                "LessThan" => $"({caption}<{text})",
                "LessThanOrEqual" => $"({caption}<={text})",
                "Between" => $"({caption}>={text} AND {caption}<={Quoted(second)})",
                "NotBetween" => $"({caption}<{text} OR {caption}>{Quoted(second)})",
                _ => null,
            };
            return condition == null ? null : $"Filter({entry.Field(filter.Level)}.AllMembers, {condition})";
        }
        if (FilterColumns.DynamicKind(type) is { } period and not (DynamicFilter.AboveAverage or DynamicFilter.BelowAverage))
            return $"Filter({entry.Unique}.Levels({filter.Level.ToString(CultureInfo.InvariantCulture)}).AllMembers, {Period(view, current + ".MemberValue", period)})";
        // Dates are asked by their value, the condition's number is a day.
        var bounds = filter.Definition.Criteria!.Elements().Select(e => PivotMarkup.Double(e, "val")).ToList();
        if (bounds.Count == 0 || bounds.Contains(null))
            return null;
        string Compared(string sign, int bound, int more = 0) => $"{current}.MemberValue{sign}CDate(\"{Day(bounds[Math.Min(bound, bounds.Count - 1)]!.Value + more)}\")";
        // A period of a timeline has its last day with all hours (measured: … >=CDate("2023-02-01") AND … <CDate("2023-04-01")).
        if (type is "dateBetween" or "dateEqual" && PivotLayout.WholeDays(filter.Definition.Criteria))
            return $"Filter({entry.Unique}.Levels({filter.Level.ToString(CultureInfo.InvariantCulture)}).AllMembers, ({Compared(">=", 0)} AND {Compared("<", 1, 1)}))";
        var asked = type switch
        {
            "dateEqual" => $"({Compared("=", 0)})",
            "dateNotEqual" => $"({Compared("<>", 0)})",
            "dateOlderThan" => $"({Compared("<", 0)})",
            "dateOlderThanOrEqual" => $"({Compared("<=", 0)})",
            "dateNewerThan" => $"({Compared(">", 0)})",
            "dateNewerThanOrEqual" => $"({Compared(">=", 0)})",
            "dateBetween" => $"({Compared(">=", 0)} AND {Compared("<=", 1)})",
            "dateNotBetween" => $"({Compared("<", 0)} OR {Compared(">", 1)})",
            _ => null,
        };
        return asked == null ? null : $"Filter({entry.Unique}.Levels({filter.Level.ToString(CultureInfo.InvariantCulture)}).AllMembers, {asked})";
    }

    public static string Day(double serial)
    {
        var date = DateSerial.ToDateTime(serial) ?? default;
        return date.ToString(date.TimeOfDay == default ? "yyyy-MM-dd" : "yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
    }

    /// <summary>The members of a level whose values hold, within each member around them, or the first and last of them.</summary>
    static string? Values(ModelView view, ModelView.Filter filter)
    {
        var (measure, criteria) = (filter.Measure!.Unique, filter.Definition.Criteria!);
        var axis = (view.Rows.Exists(p => p.Entry == filter.Entry) ? view.Rows : view.Columns).Where(p => p.Entry != null).ToList();
        var around = axis.TakeWhile(p => p.Entry != filter.Entry).ToList();
        var level = filter.Entry.Field(filter.Level) + ".AllMembers";
        string Joined(string inner) => around.Count == 0 ? inner : $"CrossJoin({string.Join(", ", around.Select(p => $"Hierarchize({p.Entry!.Field(1)}.AllMembers)").Append(inner))})";
        if (criteria.Name.LocalName == "top10")
        {
            var (bottom, amount) = (!PivotMarkup.Flag(criteria, "top", true), PivotMarkup.Text(PivotMarkup.Double(criteria, "val") ?? 0));
            var within = Joined($"Hierarchize({{{(filter.Level == 1 ? filter.Entry.All : filter.Entry.Field(filter.Level - 1) + ".AllMembers")}}})");
            var inside = $"Except(DrilldownLevel([XL_Filter_Set_0].Current AS [XL_Filter_HelperSet_0], , {around.Count.ToString(CultureInfo.InvariantCulture)},{Calculated}), [XL_Filter_HelperSet_0])";
            if (filter.Definition.Type == "count")
                inside = $"Filter({inside}, Not IsEmpty({measure}))";
            var function = (bottom ? "Bottom" : "Top") + filter.Definition.Type switch { "count" => "Count", "percent" => "Percent", _ => "Sum" };
            return $"Generate({within} AS [XL_Filter_Set_0], {function}({inside}, {amount}, {measure}))";
        }
        var bounds = criteria.Elements().Select(e => PivotMarkup.Text(PivotMarkup.Double(e, "val") ?? 0)).ToList();
        if (bounds.Count == 0)
            return null;
        var condition = filter.Definition.Type["value".Length..] switch
        {
            "Equal" => $"({measure}={bounds[0]})",
            "NotEqual" => $"({measure}<>{bounds[0]})",
            "GreaterThan" => $"({measure}>{bounds[0]})",
            "GreaterThanOrEqual" => $"({measure}>={bounds[0]})",
            "LessThan" => $"({measure}<{bounds[0]})",
            "LessThanOrEqual" => $"({measure}<={bounds[0]})",
            "Between" => $"({measure}>={bounds[0]} AND {measure}<={bounds[^1]})",
            "NotBetween" => $"({measure}<{bounds[0]} OR {measure}>{bounds[^1]})",
            _ => null,
        };
        return condition == null ? null : $"Filter({Joined($"Hierarchize({level})")}, {condition})";
    }
}
