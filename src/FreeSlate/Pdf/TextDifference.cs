using System.Globalization;

namespace FreeSlate.Pdf;

/// <summary>What has to change to make one list out of another one, with as much as possible staying as it is.</summary>
static class TextDifference
{
    /// <summary>Some items of the first list, and what stands in their place in the second one. One of the two can be empty.</summary>
    internal readonly record struct Change(int Before,int CountBefore,int After,int CountAfter);

    /// <summary>The words of a text. What is no letter and no digit stands for itself.</summary>
    internal static List<(int Start,int End)> Words(string text)
    {
        var result = new List<(int,int)>();
        for (int i = 0; i < text.Length;)
        {
            int start = i;
            bool word = Part(text,i);
            i += char.IsSurrogatePair(text,i) ? 2 : 1;
            if (word)
                while (i < text.Length && Part(text,i)) i += char.IsSurrogatePair(text,i) ? 2 : 1;
            result.Add((start,i));
        }
        return result;

        static bool Part(string text,int i) => !TextFlow.Unspaced(text[i]) && CharUnicodeInfo.GetUnicodeCategory(text,i) is UnicodeCategory.UppercaseLetter or UnicodeCategory.LowercaseLetter or
            UnicodeCategory.TitlecaseLetter or UnicodeCategory.ModifierLetter or UnicodeCategory.OtherLetter or UnicodeCategory.NonSpacingMark or UnicodeCategory.SpacingCombiningMark or
            UnicodeCategory.DecimalDigitNumber;
    }

    /// <summary>The changes in order. Between two of them something stays.</summary>
    internal static List<Change> Between<T>(IReadOnlyList<T> before,IReadOnlyList<T> after,CancellationToken token = default) where T : notnull
    {
        // Numbers are compared faster than texts.
        var numbers = new Dictionary<T,int>();
        int[] a = Numbered(before), b = Numbered(after);
        bool[] gone = new bool[a.Length], come = new bool[b.Length];
        var open = new Stack<(int,int,int,int)>([(0,a.Length,0,b.Length)]);
        while (open.TryPop(out var part))
        {
            token.ThrowIfCancellationRequested();
            var (from,to,first,last) = part;
            while (from < to && first < last && a[from] == b[first]) (from,first) = (from+1,first+1);
            while (from < to && first < last && a[to-1] == b[last-1]) (to,last) = (to-1,last-1);
            if (from == to || first == last)
            {
                Array.Fill(gone,true,from,to-from);
                Array.Fill(come,true,first,last-first);
                continue;
            }
            if (Anchors(from,to,first,last) is { Count:>0 } anchors)
            {
                foreach (var (x,y) in anchors)
                {
                    open.Push((from,x,first,y));
                    (from,first) = (x+1,y+1);
                }
                open.Push((from,to,first,last));
                continue;
            }
            if ((long)(to-from)*(last-first) <= 4_000_000) Table(from,to,first,last);
            else
            {
                Array.Fill(gone,true,from,to-from);
                Array.Fill(come,true,first,last-first);
            }
        }
        var result = new List<Change>();
        for (int i = 0, k = 0; i < a.Length || k < b.Length;)
        {
            if (i < a.Length && k < b.Length && !gone[i] && !come[k])
            {
                (i,k) = (i+1,k+1);
                continue;
            }
            var (x,y) = (i,k);
            while (i < a.Length && gone[i]) i++;
            while (k < b.Length && come[k]) k++;
            result.Add(new(x,i-x,y,k-y));
        }
        return result;

        int[] Numbered(IReadOnlyList<T> list)
        {
            var result = new int[list.Count];
            for (int i = 0; i < result.Length; i++)
            {
                if (!numbers.TryGetValue(list[i],out int number)) numbers[list[i]] = number = numbers.Count;
                result[i] = number;
            }
            return result;
        }

        // What stands exactly once in both of two parts, as many of them as follow each other in both.
        List<(int,int)> Anchors(int from,int to,int first,int last)
        {
            var once = new Dictionary<int,(int Before,int After)>();
            for (int i = from; i < to; i++) once[a[i]] = once.ContainsKey(a[i]) ? (-1,-1) : (i,-1);
            for (int k = first; k < last; k++)
                if (once.TryGetValue(b[k],out var known)) once[b[k]] = (known.Before < 0 || known.After >= 0 ? -1 : known.Before,k);
            var pairs = once.Values.Where(p => p.Before >= 0 && p.After >= 0).OrderBy(p => p.Before).ToArray();
            // The longest rising series, by the last pair of each length.
            var ends = new List<int>();
            var previous = new int[pairs.Length];
            for (int i = 0; i < pairs.Length; i++)
            {
                int low = 0, high = ends.Count;
                while (low < high)
                {
                    int middle = (low+high)/2;
                    if (pairs[ends[middle]].After < pairs[i].After) low = middle+1;
                    else high = middle;
                }
                previous[i] = low == 0 ? -1 : ends[low-1];
                if (low == ends.Count) ends.Add(i);
                else ends[low] = i;
            }
            var result = new List<(int,int)>();
            for (int i = ends.Count == 0 ? -1 : ends[^1]; i >= 0; i = previous[i]) result.Add(pairs[i]);
            result.Reverse();
            return result;
        }

        // The longest series that two short parts have in common.
        void Table(int from,int to,int first,int last)
        {
            int width = last-first+1;
            var lengths = new int[(to-from+1)*width];
            for (int i = to-1; i >= from; i--)
                for (int k = last-1; k >= first; k--)
                {
                    int at = (i-from)*width+k-first;
                    lengths[at] = a[i] == b[k] ? lengths[at+width+1]+1 : Math.Max(lengths[at+width],lengths[at+1]);
                }
            for (int i = from, k = first; i < to || k < last;)
            {
                int at = (i-from)*width+k-first;
                if (i < to && k < last && a[i] == b[k]) (i,k) = (i+1,k+1);
                else if (k == last || i < to && lengths[at+width] >= lengths[at+1]) gone[i++] = true;
                else come[k++] = true;
            }
        }
    }
}
