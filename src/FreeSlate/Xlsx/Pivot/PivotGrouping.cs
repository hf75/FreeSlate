namespace FreeSlate.Xlsx.Pivot;

/// <summary>
/// Which group of a field grouped by ranges a value falls into: a range of numbers, or a part of a date (years,
/// quarters, months, days, hours, minutes, seconds), with the group before the first range and the one after the last.
/// </summary>
static class PivotGrouping
{
    /// <summary>The place of a value's group among the grouping's items; -1 for a value no group takes.</summary>
    public static int Item(PivotGroup group, PivotValue value, bool date1904)
    {
        var items = group.Items;
        var count = items.Count;
        if (count == 0)
            return -1;
        if (value.Kind is not (PivotValueKind.Number or PivotValueKind.Date))
        {
            // Values that are no numbers keep items of their own among the groups (a blank, a text).
            for (var i = 0; i < count; i++)
            {
                if (PivotValueComparer.Instance.Equals(items[i], value))
                    return i;
            }
            // Where a field groups its own values, the blanks take the place of what lies before the first group: it is named "(blank)".
            return value.Kind == PivotValueKind.Missing && group.BaseField == group.Field.Index && items[0].Kind == PivotValueKind.Text && !items[0].Text.StartsWith('<') ? 0 : -1;
        }
        var number = value.Number;
        var (start, end) = (group.Start, group.End);
        if (group.By == PivotGroupBy.Range)
        {
            if (number < start)
                return 0;
            if (number > end)
                return count - 1;
            var interval = group.Interval > 0 ? group.Interval : 1;
            var k = (long)Math.Floor((number - start) / interval * (1 + 1e-15) + 1e-12);
            return (int)Math.Clamp(1 + k, 1, Math.Max(1, count - 2));
        }
        // Dates: days before the first one and after the last one go to the groups at the ends.
        var day = Math.Floor(number);
        if (group.By is PivotGroupBy.Years or PivotGroupBy.Quarters or PivotGroupBy.Months or PivotGroupBy.Days)
        {
            if (day < Math.Floor(start))
                return 0;
            if (day > Math.Floor(end))
                return count - 1;
        }
        else
        {
            if (number < start - 1e-9)
                return 0;
            if (number > end + 1e-9)
                return count - 1;
        }
        var serial = (int)Math.Clamp(day, 0, int.MaxValue);
        var (year, month, date) = DateSerial.ToDate(serial, date1904);
        int index;
        switch (group.By)
        {
            case PivotGroupBy.Years:
                var (first, _, _) = DateSerial.ToDate((int)Math.Clamp(Math.Floor(start), 0, int.MaxValue), date1904);
                index = 1 + year - first;
                break;
            case PivotGroupBy.Quarters:
                index = 1 + (month - 1) / 3;
                break;
            case PivotGroupBy.Months:
                index = month;
                break;
            case PivotGroupBy.Days:
                if (group.Interval > 1)
                    index = 1 + (int)Math.Floor((day - Math.Floor(start)) / group.Interval);
                else
                    index = DayOfYear(month, date);
                break;
            default:
                var seconds = (long)Math.Round((number - day) * 86400);
                if (seconds >= 86400)
                    seconds = 86399;
                index = group.By switch
                {
                    PivotGroupBy.Hours => 1 + (int)(seconds / 3600),
                    PivotGroupBy.Minutes => 1 + (int)(seconds / 60 % 60),
                    _ => 1 + (int)(seconds % 60),
                };
                break;
        }
        return Math.Clamp(index, 1, Math.Max(1, count - 2));
    }

    static readonly int[] DaysBefore = [0, 31, 60, 91, 121, 152, 182, 213, 244, 274, 305, 335];

    /// <summary>A day's place in a year of 366 days, the one with 29 February: Excel's groups of days are those of such a year.</summary>
    static int DayOfYear(int month, int day) => DaysBefore[Math.Clamp(month, 1, 12) - 1] + Math.Max(day, 1);
}
