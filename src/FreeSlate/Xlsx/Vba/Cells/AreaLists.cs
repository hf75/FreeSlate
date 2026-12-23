using System.Runtime.InteropServices;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Rectangles of a sheet put together to a range, as Excel does it (measured).</summary>
static class AreaLists
{
    /// <summary>
    /// Adds an area to those there are: one that lies in another adds nothing, those that lie in it go, and one that makes a rectangle with another becomes
    /// one with it, which stands at the end. Areas that overlap otherwise stay, cells in both counting twice.
    /// </summary>
    public static void Add(List<RangeRef> areas, RangeRef area)
    {
        while (true)
        {
            var (inside, beside) = (false, -1);
            var all = CollectionsMarshal.AsSpan(areas);
            for (var i = all.Length - 1; i >= 0; i--)
            {
                if (all[i].Contains(area))
                    return;
                if (area.Contains(all[i]))
                    inside = true;
                else if (Together(all[i], area))
                    beside = i;
            }
            if (inside)
            {
                var around = area;
                areas.RemoveAll(a => around.Contains(a));
                continue;
            }
            if (beside < 0)
                break;
            area = areas[beside].Union(area);
            areas.RemoveAt(beside);
        }
        areas.Add(area);
    }

    /// <summary>Whether two areas make a rectangle, side by side or over each other.</summary>
    static bool Together(RangeRef a, RangeRef b) =>
        a.Column == b.Column && a.LastColumn == b.LastColumn && a.Row <= b.LastRow + 1 && b.Row <= a.LastRow + 1
        || a.Row == b.Row && a.LastRow == b.LastRow && a.Column <= b.LastColumn + 1 && b.Column <= a.LastColumn + 1;

    /// <summary>What two lists have in common.</summary>
    public static List<RangeRef> Common(IReadOnlyList<RangeRef> first, IReadOnlyList<RangeRef> second)
    {
        var common = new List<RangeRef>();
        foreach (var a in first)
        {
            foreach (var b in second)
            {
                if (a.Intersect(b) is { } part)
                    Add(common, part);
            }
        }
        return common;
    }
}
