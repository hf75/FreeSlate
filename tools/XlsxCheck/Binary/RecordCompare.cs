using System.IO.Compression;
using FreeSlate.Xlsx.Xlsb;

namespace XlsxCheck.Binary;

/// <summary>
/// Holds the records of a binary workbook against those of another one of the same contents, part by part: what is the
/// same, what one of them has alone, and what differs from which byte on.
/// </summary>
sealed class RecordCompare(int show, List<string> only)
{
    readonly record struct Item(int Type, byte[] Data);

    /// <summary>How often a record of a kind of part is the same, differs, is missing in ours, is more in ours.</summary>
    public readonly SortedDictionary<string, int[]> Counts = new(StringComparer.Ordinal);

    /// <summary>Examples of what differs: the record and where it differs, with the workbooks they are from.</summary>
    public readonly Dictionary<string, (int Count, List<string> Examples)> Differences = new(StringComparer.Ordinal);

    static string Kind(string part)
    {
        var name = Path.GetFileName(part);
        var stem = new string(name.TakeWhile(c => !char.IsDigit(c) && c != '.').ToArray());
        return stem is "sheet" && part.Contains('/') ? part.Split('/')[^2].TrimEnd('s') : stem;
    }

    static List<Item> Items(byte[] part)
    {
        var items = new List<Item>();
        var reader = new RecordReader(part);
        while (reader.Read())
        {
            items.Add(new Item(reader.Type, reader.Bytes.ToArray()));
            // Behind the end of a shared workbook's history stands what the part held before.
            if (reader.Type == Brt.EOF)
                break;
        }
        return items;
    }

    static Dictionary<string, byte[]> Parts(byte[] file)
    {
        var parts = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        using var zip = new ZipArchive(new MemoryStream(file));
        foreach (var entry in zip.Entries)
        {
            using var stream = entry.Open();
            using var copy = new MemoryStream();
            stream.CopyTo(copy);
            parts[entry.FullName] = copy.ToArray();
        }
        return parts;
    }

    /// <summary>Records whose order means nothing, or stands for numbers Excel gives anew: compared as what there is of them.</summary>
    static bool Listed(string kind, int type) => kind switch
    {
        "sharedStrings" => type == Brt.SSTItem,
        "styles" => type is Brt.Fmt or Brt.Font or Brt.Fill or Brt.Border or Brt.XF,
        "workbook" => type is Brt.Name or Brt.UserBookView,
        "worksheet" => type is Brt.MergeCell,
        _ => false,
    };

    static bool Raw(string part) =>
        part.Contains("printerSettings", StringComparison.OrdinalIgnoreCase) || part.Contains("vbaProject", StringComparison.OrdinalIgnoreCase) || part.Contains("activeX", StringComparison.OrdinalIgnoreCase)
        || part.Contains("embeddings", StringComparison.OrdinalIgnoreCase) || part.Contains("customProperty", StringComparison.OrdinalIgnoreCase) || part.Contains("binaryIndex", StringComparison.OrdinalIgnoreCase);

    /// <summary>Compares two files; the lines say which parts one of them has alone.</summary>
    public List<string> Compare(string book, byte[] excel, byte[] engine)
    {
        var lines = new List<string>();
        var (theirs, ours) = (Parts(excel), Parts(engine));
        RecordMeaning? first = null, second = null;
        foreach (var name in theirs.Keys.Where(n => !ours.ContainsKey(n) && !n.Contains("binaryIndex")).Order(StringComparer.Ordinal))
            lines.Add($"missing: {name}");
        foreach (var name in ours.Keys.Where(n => !theirs.ContainsKey(n)).Order(StringComparer.Ordinal))
            lines.Add($"more: {name}");
        foreach (var name in theirs.Keys.Where(n => n.EndsWith(".bin", StringComparison.OrdinalIgnoreCase) && ours.ContainsKey(n) && !Raw(n)).Order(StringComparer.Ordinal))
        {
            // The two number their parts of a kind alike, as they are parts of the same workbook.
            if (only.Count > 0 && !only.Any(o => name.Contains(o, StringComparison.OrdinalIgnoreCase)))
                continue;
            Compare(book + " " + name, "/" + name, Kind(name), Items(theirs[name]), Items(ours[name]), new Lazy<RecordMeaning>(() => first ??= new RecordMeaning(excel)), new Lazy<RecordMeaning>(() => second ??= new RecordMeaning(engine)));
        }
        return lines;
    }

    void Compare(string where, string part, string kind, List<Item> excel, List<Item> engine, Lazy<RecordMeaning> theirs, Lazy<RecordMeaning> ours)
    {
        foreach (var type in excel.Concat(engine).Select(i => i.Type).Distinct().Where(t => Listed(kind, t)).ToList())
        {
            var left = excel.Where(i => i.Type == type).GroupBy(i => theirs.Value.Text(part, type, i.Data)).ToDictionary(g => g.Key, g => g.Count());
            var right = engine.Where(i => i.Type == type).GroupBy(i => ours.Value.Text(part, type, i.Data)).ToDictionary(g => g.Key, g => g.Count());
            foreach (var (text, count) in left)
            {
                var other = right.GetValueOrDefault(text);
                Count(kind, type, 0, Math.Min(count, other));
                if (count <= other)
                    continue;
                Count(kind, type, 2, count - other);
                Note($"{kind} {Name(type)}: missing", $"{where} {count - other} x {Short(text)}");
            }
            foreach (var (text, count) in right)
            {
                var other = left.GetValueOrDefault(text);
                if (count <= other)
                    continue;
                Count(kind, type, 3, count - other);
                Note($"{kind} {Name(type)}: more", $"{where} {count - other} x {Short(text)}");
            }
        }
        excel = excel.Where(i => !Listed(kind, i.Type)).ToList();
        engine = engine.Where(i => !Listed(kind, i.Type)).ToList();
        int i = 0, j = 0;
        while (i < excel.Count || j < engine.Count)
        {
            if (i < excel.Count && j < engine.Count && excel[i].Type == engine[j].Type)
            {
                var (a, b) = (excel[i++], engine[j++]);
                var same = a.Data.AsSpan().SequenceEqual(b.Data) && a.Type is not (Brt.CellIsst or Brt.CellBlank or Brt.CellRk or Brt.CellReal)
                    || theirs.Value.Text(part, a.Type, a.Data) == ours.Value.Text(part, b.Type, b.Data);
                Count(kind, a.Type, same ? 0 : 1, 1);
                if (!same)
                    Differ(kind, a, b, where, i - 1, theirs.Value.Text(part, a.Type, a.Data), ours.Value.Text(part, b.Type, b.Data));
                continue;
            }
            // The nearest place where the two go on alike: what lies before it is in one of them alone.
            var (skipA, skipB) = Nearest(excel, i, engine, j);
            for (var k = 0; k < skipA; k++, i++)
            {
                Count(kind, excel[i].Type, 2, 1);
                Note($"{kind} {Name(excel[i].Type)}: missing", $"{where} #{i}: {Hex(excel[i].Data, 0)}");
            }
            for (var k = 0; k < skipB; k++, j++)
            {
                Count(kind, engine[j].Type, 3, 1);
                Note($"{kind} {Name(engine[j].Type)}: more", $"{where} #{j}: {Hex(engine[j].Data, 0)}");
            }
        }
    }

    static (int A, int B) Nearest(List<Item> a, int i, List<Item> b, int j)
    {
        const int Far = 400;
        for (var sum = 1; sum <= Far; sum++)
        {
            for (var x = 0; x <= sum; x++)
            {
                var y = sum - x;
                if (i + x < a.Count && j + y < b.Count && a[i + x].Type == b[j + y].Type
                    && (i + x + 1 >= a.Count || j + y + 1 >= b.Count || a[i + x + 1].Type == b[j + y + 1].Type || a[i + x].Data.AsSpan().SequenceEqual(b[j + y].Data)))
                    return (x, y);
            }
        }
        return (Math.Min(Far, a.Count - i), Math.Min(Far, b.Count - j));
    }

    static string Short(string text) => text.Length > 400 ? text[..400] + "…" : text;

    void Differ(string kind, Item a, Item b, string where, int number, string theirs, string ours)
    {
        if (theirs.Contains(' ') && theirs != ours && a.Type is not (Brt.HLink or Brt.Drawing))
        {
            // What the two say, from a little before the place where they differ.
            var first = 0;
            while (first < theirs.Length && first < ours.Length && theirs[first] == ours[first])
                first++;
            var from = Math.Max(0, first - 40);
            Note($"{kind} {Name(a.Type)}", $"{where} #{number}\n          Excel  {Short(theirs[from..])}\n          engine {Short(ours[from..])}");
            return;
        }
        var at = 0;
        while (at < a.Data.Length && at < b.Data.Length && a.Data[at] == b.Data[at])
            at++;
        var lengths = a.Data.Length == b.Data.Length ? "" : $" ({a.Data.Length}/{b.Data.Length} bytes)";
        Note($"{kind} {Name(a.Type)} at {(at > 48 ? "48+" : at)}", $"{where} #{number}{lengths}\n          Excel  {Hex(a.Data, at)}\n          engine {Hex(b.Data, at)}");
    }

    void Count(string kind, int type, int column, int number)
    {
        var key = kind + " " + Name(type);
        if (!Counts.TryGetValue(key, out var counts))
            Counts[key] = counts = new int[4];
        counts[column] += number;
    }

    void Note(string what, string example)
    {
        if (!Differences.TryGetValue(what, out var entry))
            entry = (0, []);
        if (entry.Examples.Count < show)
            entry.Examples.Add(example);
        Differences[what] = (entry.Count + 1, entry.Examples);
    }

    static string Name(int type) => Checks.XlsbRecordNames.Name(type);

    /// <summary>The bytes around a place, the byte there after a bar.</summary>
    static string Hex(byte[] data, int at)
    {
        var start = Math.Max(0, at - 12);
        var end = Math.Min(data.Length, start + 72);
        return (start > 0 ? "…" : "") + Convert.ToHexString(data, start, Math.Min(at, data.Length) - start) + "|" + Convert.ToHexString(data, Math.Min(at, data.Length), Math.Max(0, end - at)) + (end < data.Length ? "…" : "");
    }
}
