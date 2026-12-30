using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// Merged ranges that share cells, as LibreOffice has them where a cell that is covered spans others itself; it prints each as it is. Excel opens no workbook of its own
/// with such ones, and makes one of them where it reads them from OpenDocument: the cells around both (measured). A workbook keeps them as its file says them, and they
/// become one where it is saved for Excel.
/// </summary>
static class CrossedMerges
{
    /// <summary>How many ranges are made one with others at the most, and how many are looked at for that: no file means more. What lies over another one is left out then.</summary>
    const int MaxJoined = 1000, MaxSteps = 20_000_000;

    /// <summary>Whether ranges share cells.</summary>
    public static bool In(IReadOnlyList<RangeRef> ranges) => Joined(ranges).Count != ranges.Count;

    /// <summary>The ranges with those that share cells made one, by their first rows.</summary>
    public static List<RangeRef> Joined(IReadOnlyList<RangeRef> ranges)
    {
        var list = ranges.OrderBy(r => r.Row).ToList();
        var (again, joined, steps) = (true, 0, 0);
        while (again)
        {
            again = false;
            // Those the current row lies in, by their first columns; none of them shares cells with another.
            var open = new Dictionary<int, int>();
            var starts = new List<int>();
            var ends = new PriorityQueue<int, int>();
            var dropped = new HashSet<int>();
            for (var i = 0; i < list.Count; i++, steps = Math.Min(steps + 1, MaxSteps))
            {
                var range = list[i];
                while (ends.TryPeek(out var done, out var bottom) && bottom < range.Row)
                {
                    ends.Dequeue();
                    starts.RemoveAt(starts.BinarySearch(list[done].Column));
                    open.Remove(list[done].Column);
                }
                var at = starts.BinarySearch(range.Column);
                var before = at >= 0 ? at : ~at - 1;
                var other = before >= 0 && list[open[starts[before]]].LastColumn >= range.Column ? open[starts[before]]
                    : at < 0 && ~at < starts.Count && starts[~at] <= range.LastColumn ? open[starts[~at]] : -1;
                if (other < 0)
                {
                    starts.Insert(~at, range.Column);
                    open[range.Column] = i;
                    ends.Enqueue(i, range.LastRow);
                    continue;
                }
                if (++joined > MaxJoined || steps >= MaxSteps)
                {
                    dropped.Add(i);
                    continue;
                }
                var with = list[other];
                list[other] = new RangeRef(with.Row, Math.Min(with.Column, range.Column), Math.Max(with.LastRow, range.LastRow), Math.Max(with.LastColumn, range.LastColumn));
                list.RemoveAt(i);
                again = true;
                break;
            }
            if (!again && dropped.Count > 0)
            {
                var place = 0;
                list.RemoveAll(_ => dropped.Contains(place++));
            }
        }
        return list;
    }

    /// <summary>The markup of a sheet's merged ranges with those that share cells made one.</summary>
    public static string Joined(string markup)
    {
        if (SheetMarkup.Parse(markup) is not { } element)
            return markup;
        var ranges = new List<RangeRef>();
        foreach (var merge in element.Elements())
        {
            if ((string?)merge.Attribute("ref") is { } text && RangeRef.TryParse(text, out var range))
                ranges.Add(range);
        }
        var joined = Joined(ranges);
        var text2 = new StringBuilder("<mergeCells count=\"").Append(joined.Count.ToString(CultureInfo.InvariantCulture)).Append("\">");
        foreach (var range in joined)
            text2.Append("<mergeCell ref=\"").Append(range.ToMarkup()).Append("\"/>");
        return text2.Append("</mergeCells>").ToString();
    }
}
