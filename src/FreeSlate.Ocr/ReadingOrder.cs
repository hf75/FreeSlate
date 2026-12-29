namespace FreeSlate.Ocr;

/// <summary>Puts the lines of a page in the order in which somebody reads them: columns one after the other, the rest from the top.</summary>
static class ReadingOrder
{
    internal readonly record struct Box(int Id,double Left,double Top,double Right,double Bottom)
    {
        internal double High => Bottom-Top;
        internal double Middle => (Top+Bottom)/2;
    }

    internal static List<int> Of(IReadOnlyList<Box> boxes)
    {
        var result = new List<int>();
        Read(boxes,result,0);
        return result;
    }

    static void Read(IReadOnlyList<Box> boxes,List<int> result,int depth)
    {
        var rows = Rows(boxes);
        for (int first = 0; first < rows.Count;)
        {
            if (depth < 8 && Columns(rows,first) is var (last,gutters))
            {
                var several = rows.Skip(first).Take(last-first+1).SelectMany(r => r).ToArray();
                foreach (var column in several.GroupBy(b => gutters.Count(g => (b.Left+b.Right)/2 > g)).OrderBy(g => g.Key)) Read([.. column],result,depth+1);
                first = last+1;
            }
            else result.AddRange(rows[first++].Select(b => b.Id));
        }
    }

    // What stands beside each other, from the left to the right.
    static List<List<Box>> Rows(IReadOnlyList<Box> boxes)
    {
        var rows = new List<List<Box>>();
        double low = 0;
        foreach (var box in boxes.OrderBy(b => b.Middle))
        {
            // Its middle lies above the lower part of the row.
            if (rows.Count == 0 || box.Middle > low) rows.Add([]);
            rows[^1].Add(box);
            low = rows[^1].Average(b => b.Middle)+.4*rows[^1].Average(b => b.High);
        }
        foreach (var row in rows) row.Sort((a,b) => a.Left.CompareTo(b.Left));
        return rows;
    }

    // Rows from one on that are parts of columns: the same places between them stay empty.
    static (int Last,double[] Gutters)? Columns(List<List<Box>> rows,int first)
    {
        double left = rows.Min(r => r[0].Left), right = rows.Max(r => r.Max(b => b.Right)), high = Median(rows.SelectMany(r => r).Select(b => b.High));
        List<(double From,double To)> free = [(left,right)];
        int last = first-1;
        for (int i = first; i < rows.Count; i++)
        {
            var rest = free;
            foreach (var box in rows[i]) rest = [.. rest.SelectMany(f => new[] { (f.From,To:Math.Min(f.To,box.Left)),(From:Math.Max(f.From,box.Right),f.To) }).Where(f => f.To-f.From >= .8*high)];
            // Text on both sides, now or below.
            var all = rows.Skip(first).Take(i-first+1).SelectMany(r => r).ToArray();
            if (!rest.Exists(f => all.Any(b => b.Right <= f.From+.1) || all.Any(b => b.Left >= f.To-.1)) || i > first && !rest.Exists(f => Between(f,first,i))) break;
            (free,last) = (rest,i);
        }
        if (last <= first) return null;
        var gutters = free.Where(f => Between(f,first,last)).ToArray();
        if (gutters.Length == 0) return null;
        // Columns of text have long lines, those of a table are read row by row.
        var parts = rows.Skip(first).Take(last-first+1).SelectMany(r => r).GroupBy(b => gutters.Count(g => (b.Left+b.Right)/2 > g.From)).ToArray();
        if (parts.Count(p => Median(p.Select(b => (b.Right-b.Left)/b.High)) >= 7) < parts.Length || parts.Any(p => p.Count() < 2)) return null;
        return (last,[.. gutters.Select(g => (g.From+g.To)/2)]);

        bool Between((double From,double To) gap,int from,int to)
        {
            var all = rows.Skip(from).Take(to-from+1).SelectMany(r => r);
            return all.Any(b => b.Right <= gap.From+.1) && all.Any(b => b.Left >= gap.To-.1);
        }
    }

    static double Median(IEnumerable<double> values)
    {
        var sorted = values.Order().ToArray();
        return sorted.Length == 0 ? 0 : sorted[sorted.Length/2];
    }
}
