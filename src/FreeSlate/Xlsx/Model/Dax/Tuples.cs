using System.Runtime.InteropServices;

namespace FreeSlate.Xlsx.Model.Dax;

/// <summary>Rows of codes: which are the same, and where one stands among others.</summary>
static class Tuples
{
    /// <summary>For each row the first that has the same codes in every column.</summary>
    /// <param name="columns">For each column the code of each row.</param>
    /// <param name="distinct">How many different rows there are.</param>
    public static int[] Firsts(int[][] columns, int rows, out int distinct)
    {
        var first = new int[rows];
        if (columns.Length == 0)
        {
            distinct = Math.Min(rows, 1);
            return first;
        }
        // Column after column: the groups so far and the code within make the next groups, numbered in the order of their first rows.
        var groups = new int[rows];
        var count = Group(columns[0], null, groups);
        for (var i = 1; i < columns.Length && count < rows; i++)
            count = Group(columns[i], groups, groups);
        var firsts = new int[count];
        Array.Fill(firsts, -1);
        for (var row = 0; row < rows; row++)
        {
            ref var of = ref firsts[groups[row]];
            if (of < 0)
                of = row;
            first[row] = of;
        }
        distinct = count;
        return first;
    }

    /// <summary>The group of each row by several columns, numbered in the order of their first rows.</summary>
    /// <returns>How many groups there are.</returns>
    public static int Groups(ReadOnlySpan<int[]> columns, int rows, out int[] groups)
    {
        groups = new int[rows];
        if (columns.Length == 0)
            return Math.Min(rows, 1);
        var count = Group(columns[0], null, groups);
        for (var i = 1; i < columns.Length; i++)
            count = Group(columns[i], groups, groups);
        return count;
    }

    /// <summary>The rows sorted by their groups, those of one in their order: where each group starts, at last where the rows end, and the rows.</summary>
    /// <param name="groupOf">For each row its group; below zero for none.</param>
    public static (int[] Starts, int[] Rows) Sorted(ReadOnlySpan<int> groupOf, int count)
    {
        var starts = new int[count + 1];
        foreach (var group in groupOf)
        {
            if (group >= 0)
                starts[group + 1]++;
        }
        for (var group = 0; group < count; group++)
            starts[group + 1] += starts[group];
        var (next, rows) = (starts[..count], new int[starts[count]]);
        for (var row = 0; row < groupOf.Length; row++)
        {
            if (groupOf[row] >= 0)
                rows[next[groupOf[row]]++] = row;
        }
        return (starts, rows);
    }

    /// <summary>The pairs of a row of one table and one of another that have the same codes in some columns; without columns each with each.</summary>
    /// <param name="columns">The codes of the rows of both, and how many there are; below zero stands one that no other row has.</param>
    public static (int[] One, int[] Other) Joined(IReadOnlyList<(int[] One, int[] Other, int Width)> columns, int one, int other, Run run)
    {
        int[] mine, others;
        if (columns.Count == 0)
        {
            var all = run.Fits((long)one * other);
            (mine, others) = (new int[all], new int[all]);
            for (int a = 0, at = 0; a < one; a++)
            {
                for (var b = 0; b < other; b++, at++)
                    (mine[at], others[at]) = (a, b);
            }
            return (mine, others);
        }
        var index = new TupleIndex([.. columns.Select(c => c.Other)], [.. columns.Select(c => c.Width)], other);
        var (starts, rows) = Sorted(index.Ids, index.Count);
        var (ids, count) = (new int[one], 0L);
        for (var a = 0; a < ids.Length; a++)
        {
            ids[a] = index.Count == 0 ? -1 : 0;
            for (var i = 0; i < columns.Count; i++)
                ids[a] = index.Next(i, ids[a], columns[i].One[a]);
            if (ids[a] >= 0)
                count += starts[ids[a] + 1] - starts[ids[a]];
        }
        (mine, others) = (new int[run.Fits(count)], new int[(int)count]);
        for (int a = 0, at = 0; a < ids.Length; a++)
        {
            if (ids[a] < 0)
                continue;
            foreach (var b in rows.AsSpan(starts[ids[a]]..starts[ids[a] + 1]))
                (mine[at], others[at++]) = (a, b);
        }
        return (mine, others);
    }

    /// <summary>Codes for grouping: where some stand below zero, for values a column does not have, all one higher.</summary>
    public static int[] Risen(int[] codes) => Array.TrueForAll(codes, c => c >= 0) ? codes : Array.ConvertAll(codes, c => c + 1);

    /// <summary>Splits groups by the codes of one more column.</summary>
    static int Group(int[] codes, int[]? outer, int[] into)
    {
        var rows = into.Length;
        var highest = 0;
        for (var row = 0; row < rows; row++)
            highest = Math.Max(highest, codes[row]);
        var count = 0;
        if (outer == null)
        {
            if (highest <= Math.Max(1024, 4L * rows))
            {
                var places = new int[highest + 1];
                for (var row = 0; row < rows; row++)
                {
                    ref var place = ref places[codes[row]];
                    if (place == 0)
                        place = ++count;
                    into[row] = place - 1;
                }
                return count;
            }
            var known = new Dictionary<int, int>();
            for (var row = 0; row < rows; row++)
            {
                ref var place = ref CollectionsMarshal.GetValueRefOrAddDefault(known, codes[row], out var there);
                if (!there)
                    place = count++;
                into[row] = place;
            }
            return count;
        }
        var outerCount = 0;
        for (var row = 0; row < rows; row++)
            outerCount = Math.Max(outerCount, outer[row] + 1);
        var width = (long)highest + 1;
        if (width * outerCount <= Math.Max(4096, 4L * rows))
        {
            var places = new int[(int)(width * outerCount)];
            for (var row = 0; row < rows; row++)
            {
                ref var place = ref places[outer[row] * width + codes[row]];
                if (place == 0)
                    place = ++count;
                into[row] = place - 1;
            }
            return count;
        }
        var pairs = new Dictionary<long, int>();
        for (var row = 0; row < rows; row++)
        {
            ref var place = ref CollectionsMarshal.GetValueRefOrAddDefault(pairs, outer[row] * width + codes[row], out var there);
            if (!there)
                place = count++;
            into[row] = place;
        }
        return count;
    }
}
