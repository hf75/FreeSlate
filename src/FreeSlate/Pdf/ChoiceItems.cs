namespace FreeSlate.Pdf;

// Opt contains the export value first and the display string second. Files
// in the wild use either string for V. Match the names first for values
// read from a PDF and honour I only when it denotes exactly the same items.
internal sealed class ChoiceItems(IReadOnlyList<string> labels, IReadOnlyList<string> exports)
{
    internal IReadOnlyList<string> Exports => exports;
    internal IReadOnlyList<string> Labels => labels;
    internal static ChoiceItems Read(PdfFile file, object?[] items)
    {
        if (items.Length > 1_000_000) throw new InvalidDataException("PDF choice count limit.");
        var keys = new string[items.Length];
        var names = new string[items.Length];
        long budget = 32_000_000;
        string ReadText(object? item)
        {
            string value = file.Text(item);
            if ((budget -= value.Length+1) < 0) throw new InvalidDataException("PDF choice data limit.");
            return value;
        }
        for (int i = 0; i < items.Length; i++)
        {
            var raw = file.Resolve(items[i]);
            if (raw is object?[] { Length: >=2 } pair)
                (keys[i],names[i]) = (ReadText(pair[0]),ReadText(pair[1]));
            else keys[i] = names[i] = ReadText(raw);
        }
        return new(Array.AsReadOnly(names),Array.AsReadOnly(keys));
    }

    internal int[] Match(IReadOnlyList<string> values, double[] indices, bool preferExports = false)
    {
        if (values.Count == 0 || labels.Count == 0) return [];
        if (values.Count > 65536) throw new InvalidDataException("PDF selected item count limit.");
        var missing = new Dictionary<string,int>(StringComparer.Ordinal);
        foreach (var v in values) missing[v] = missing.GetValueOrDefault(v)+1;
        // I distinguishes repeated options. V names an item by its display
        // string. An export spelling may be used for compatibility only
        // when there is no label with that spelling anywhere in Opt.
        if (indices.Length == values.Count)
        {
            int last = -1;
            var exact = new List<int>();
            var wanted = new Dictionary<string,int>(missing,StringComparer.Ordinal);
            HashSet<string>? names = null;
            foreach (var index in indices)
            {
                if (index <= last || index >= labels.Count || index != (int)index) break;
                last = (int)index;
                string value = preferExports ? exports[last] : labels[last];
                if (!wanted.TryGetValue(value,out int n))
                {
                    value = exports[last];
                    if (preferExports || !wanted.TryGetValue(value,out n) ||
                        (names ??= new(labels,StringComparer.Ordinal)).Contains(value)) break;
                }
                if (n == 1) wanted.Remove(value);
                else wanted[value] = n-1;
                exact.Add(last);
            }
            if (exact.Count == values.Count) return exact.ToArray();
        }
        HashSet<int> selected = [];
        void From(IReadOnlyList<string> list)
        {
            for (int i = 0; i < list.Count && missing.Count > 0; i++)
                if (missing.TryGetValue(list[i],out int count) && selected.Add(i))
                {
                    if (count == 1) missing.Remove(list[i]);
                    else missing[list[i]] = count-1;
                }
        }
        From(preferExports ? exports : labels);
        if (!preferExports) From(exports);
        return selected.Order().ToArray();
    }
}
