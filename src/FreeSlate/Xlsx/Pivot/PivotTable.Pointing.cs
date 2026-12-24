using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Pivot;

// The formula for a cell of a table somebody points at while typing one.
public sealed partial class PivotTable
{
    /// <summary>
    /// What Excel writes into a formula when somebody who types it points at a value of the table: <c>GETPIVOTDATA("Amount",$A$3,"Region","East")</c>,
    /// which finds the value also after the table has moved it. A table with one data field has it named as its source is, one with several by
    /// their captions; the items stand in the order of the cache's fields. In a table on the data model all is told by the names of MDX:
    /// <c>GETPIVOTDATA("[Measures].[Total]",$A$3,"[Products].[Color]","[Products].[Color].&amp;[Red]")</c>.
    /// </summary>
    /// <param name="cell">A cell of the table's values, "B5".</param>
    /// <param name="from">The sheet the formula is for; null for the table's own.</param>
    /// <returns>The call, without the = a formula begins with; null for a cell that shows no value of the table: there a formula names the cell itself.</returns>
    public string? DataFormula(string cell, Worksheet? from = null)
    {
        // Measured by typing = into a cell of Excel and going to a value with the arrow keys; the items' forms are those of the engine's step "pointing at a pivot table".
        var (at, report) = (CellRef.Parse(cell), new PivotReport(this));
        if (!OnSheet || report.Items(at) is not { } items || report.DataField(at) is not (>= 0 and var data) || data >= Definition.DataFields.Count)
            return null;
        var (cache, model) = (Cache, IsOnModel);
        var (field, corner) = (Definition.DataFields[data], Location.First);
        var text = new StringBuilder("GETPIVOTDATA(").Append(Quoted(model || Definition.DataFields.Count == 1 ? cache.Fields[field.Field].Name : field.Name)).Append(',')
            .Append(from == null || from == Sheet ? $"${CellRef.ColumnName(corner.Column)}${corner.Row + 1}" : Sheet.Absolute(new RangeRef(corner.Row, corner.Column, corner.Row, corner.Column)));
        if (model)
        {
            // Each hierarchy once, with the member farthest down.
            var fields = ModelFields.Of(Workbook);
            var named = new List<(int First, string Hierarchy, string Member)>();
            foreach (var group in items.Select(i => (i.Field, i.Item, Of: fields.Find(cache.Fields[i.Field].Name))).Where(i => i.Of != null).GroupBy(i => i.Of!.Value.Entry))
            {
                var deepest = group.MaxBy(i => i.Of!.Value.Level);
                var member = ModelView.Names(cache.Fields[deepest.Field]).ElementAtOrDefault(Definition.Fields[deepest.Field].Items[deepest.Item].Index) ?? "";
                named.Add((cache.Fields.First(f => string.Equals(f.Name, group.Key.Field(1), StringComparison.OrdinalIgnoreCase)).Index, group.Key.Unique, member));
            }
            foreach (var (_, hierarchy, member) in named.OrderBy(n => n.First))
                text.Append(',').Append(Quoted(hierarchy)).Append(',').Append(Quoted(member));
        }
        else
        {
            foreach (var (index, item) in items.OrderBy(i => i.Field))
                text.Append(',').Append(Quoted(Definition.Fields[index].Caption ?? cache.Fields[index].Name)).Append(',').Append(Argument(index, Definition.Fields[index].Items[item]));
        }
        return text.Append(')').ToString();

        static string Quoted(string text) => "\"" + text.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"";

        static string Plain(double number) => number.ToString("R", CultureInfo.InvariantCulture);

        // An item as the function takes it: a text, a number, a date as DATE(…), a blank as an argument left out, groups by their numbers.
        string Argument(int index, ItemDefinition item)
        {
            if (item.Caption != null)
                return Quoted(item.Caption);
            var values = cache.Fields[index].TableItems;
            if ((uint)item.Index >= (uint)values.Count)
                return "";
            var value = values[item.Index];
            // The groups before the first and behind the last one have no number.
            if (cache.Fields[index].Group is { Items.Count: > 0, By: not PivotGroupBy.Items } group && item.Index > 0 && item.Index < values.Count - 1)
            {
                var step = group.Interval > 0 ? group.Interval : 1;
                switch (group.By)
                {
                    case PivotGroupBy.Range:
                        return Plain(group.Start + (item.Index - 1) * step);
                    // The first day of several (not measured).
                    case PivotGroupBy.Days when group.Interval > 1:
                        return Date(Math.Floor(group.Start) + (item.Index - 1) * step);
                    case PivotGroupBy.Years:
                        return value.Kind == PivotValueKind.Text && int.TryParse(value.Text, NumberStyles.None, CultureInfo.InvariantCulture, out var year) ? Plain(year) : Quoted(value.Text);
                    case PivotGroupBy.Hours or PivotGroupBy.Minutes or PivotGroupBy.Seconds:
                        return Plain(item.Index - 1);
                    default:
                        return Plain(item.Index);
                }
            }
            return value.Kind switch
            {
                PivotValueKind.Missing => "",
                PivotValueKind.Number => Plain(value.Number),
                PivotValueKind.Date => Date(value.Number),
                PivotValueKind.Logical => value.Logical ? "TRUE" : "FALSE",
                _ => Quoted(PivotText.Label(value, Workbook)),
            };
        }

        string Date(double serial)
        {
            if (DateSerial.ToDateTime(serial, Workbook.Date1904) is not { } date)
                return Plain(serial);
            var time = $"TIME({date.Hour.ToString(CultureInfo.InvariantCulture)},{date.Minute.ToString(CultureInfo.InvariantCulture)},{date.Second.ToString(CultureInfo.InvariantCulture)})";
            // A time of day alone has no date (not measured).
            if (serial < 1)
                return time;
            var day = $"DATE({date.Year.ToString(CultureInfo.InvariantCulture)},{date.Month.ToString(CultureInfo.InvariantCulture)},{date.Day.ToString(CultureInfo.InvariantCulture)})";
            return date.TimeOfDay == default ? day : day + "+" + time;
        }
    }
}
