namespace FreeSlate.Xlsx.Xlsb;

/// <summary>What a conversion did not carry over: the records it skipped, by part kind and type, and what it noted.</summary>
sealed class Diagnostics
{
    public readonly SortedDictionary<string, SortedDictionary<int, int>> Skips = new(StringComparer.Ordinal);

    public readonly List<string> Notes = [];

    public void Skipped(string part, int type)
    {
        if (!Skips.TryGetValue(part, out var types))
            Skips[part] = types = [];
        types[type] = types.GetValueOrDefault(type) + 1;
    }

    public void Note(string part, string what)
    {
        if (Notes.Count < 1000)
            Notes.Add(part + ": " + what);
    }
}
