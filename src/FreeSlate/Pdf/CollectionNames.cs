using System.Globalization;
using System.Text;

namespace FreeSlate.Pdf;

// ISO 32000-2, 12.3.5.2. Never map these names to a host file system.
static class CollectionNames
{
    static readonly Lazy<Dictionary<int,string>> mappings = new(() =>
    {
        using var data = typeof(CollectionNames).Assembly.GetManifestResourceStream("PdfCaseFolding.bin") ??
            throw new InvalidDataException("Missing PDF case folding table.");
        using var reader = new BinaryReader(data);
        var map = new Dictionary<int,string>();
        for (int i = reader.ReadInt32(); i > 0; i--)
            map.Add(reader.ReadInt32(), Encoding.UTF8.GetString(reader.ReadBytes(reader.ReadByte())));
        return map;
    });

    internal static string Fold(string name)
    {
        // Unicode default full case folding. OrdinalIgnoreCase would, for
        // instance, miss expansions into several characters.
        var text = new StringBuilder(name.Length);
        var map = mappings.Value;
        foreach (Rune rune in name.EnumerateRunes())
            if (map.TryGetValue(rune.Value, out string? folded)) text.Append(folded);
            else text.Append(rune);
        return text.ToString();
    }

    internal static bool Valid(string? name)
    {
        if (name is not { Length: > 0 and <= 510 } || name[^1] == '.' ||
            name.AsSpan().IndexOfAny("\0/\\:*\"<>|") >= 0) return false;
        int count = 0;
        for (int i = 0; i < name.Length;)
        {
            if (++count > 255 || !Rune.TryGetRuneAt(name, i, out var rune)) return false;
            i += rune.Utf16SequenceLength;
        }
        return true;
    }

    internal static (int Folder, string Name, bool Tagged) Associate(string key, int root,
        HashSet<int> ids, string fallback)
    {
        if (key.Length > 0 && key[0] == '<' && key.IndexOf('>') is int end && end > 1 &&
            int.TryParse(key.AsSpan(1, end - 1), NumberStyles.None, CultureInfo.InvariantCulture, out int id) &&
            key.AsSpan(1, end - 1).IndexOfAnyExceptInRange('0', '9') < 0 && ids.Contains(id) &&
            Valid(key[(end + 1)..]))
            return (id, key[(end + 1)..], true);
        return (root, Valid(key) ? key : fallback, false);
    }

    internal static string Key(int id, string name) =>
        "<" + id.ToString(CultureInfo.InvariantCulture) + ">" + name;

    internal static bool Layout(string? name) =>
        name is "D" or "T" or "H" or "FilmStrip" or "FreeForm" or "Linear" or "Tree";

    internal static int Compare(IReadOnlyDictionary<string,PdfCollectionValue> a,
        IReadOnlyDictionary<string,PdfCollectionValue> b, IReadOnlyList<PdfCollectionSort> order)
    {
        foreach (var field in order)
        {
            var x = a.GetValueOrDefault(field.Key);
            var y = b.GetValueOrDefault(field.Key);
            int compared = x?.Number != null || y?.Number != null ? Nullable.Compare(x?.Number, y?.Number) :
                x?.DateOrder != null || y?.DateOrder != null ? Nullable.Compare(x?.DateOrder, y?.DateOrder) :
                string.CompareOrdinal(x?.HasData == true ? x.Text : null, y?.HasData == true ? y.Text : null);
            if (compared == 0 && x?.Number != null && y?.Number != null)
                compared = PdfFile.CompareDigits(x.Text,y.Text);
            if (compared != 0) return field.Ascending ? compared : -compared;
        }
        return 0;
    }

    internal static bool FreeRanges(PdfFile file, Dict root, IEnumerable<int> ids, out List<(int Low,int High)> ranges)
    {
        ranges = [];
        var used = ids.Order().ToArray();
        if (file.Resolve(root.Get("Free")) is not { } raw)
        {
            long next = 0;
            foreach (int id in used)
            {
                if (next < id) ranges.Add(((int)next, id - 1));
                next = (long)id + 1;
            }
            if (next <= int.MaxValue) ranges.Add(((int)next, int.MaxValue));
            return true;
        }
        if (raw is not object?[] values || values.Length % 2 != 0) return false;
        if (values.Length > 262144) throw new InvalidDataException("PDF collection free range limit.");
        for (int i = 0; i < values.Length; i += 2)
        {
            object? a = file.Resolve(values[i]), b = file.Resolve(values[i + 1]);
            if (!file.IntegerValue(a) || !file.IntegerValue(b) ||
                a is not double low || b is not double high || low > high || high > int.MaxValue) return false;
            int pos = Array.BinarySearch(used, (int)low);
            if (pos >= 0 || ~pos < used.Length && used[~pos] <= high) return false;
            ranges.Add(((int)low, (int)high));
        }
        // Overlapping runs, if supplied, name the same available identifiers.
        // Consume all their occurrences together.
        ranges.Sort();
        int n = 0;
        for (int i = 0; i < ranges.Count; i++)
        {
            var pair = ranges[i];
            if (n > 0 && pair.Low <= (long)ranges[n - 1].High + 1)
                ranges[n - 1] = (ranges[n - 1].Low, Math.Max(pair.High, ranges[n - 1].High));
            else ranges[n++] = pair;
        }
        ranges.RemoveRange(n, ranges.Count - n);
        return true;
    }
}
