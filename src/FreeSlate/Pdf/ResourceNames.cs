using System.Globalization;

namespace FreeSlate.Pdf;

/// <summary>7.8.3. A copy of the names by which a program refers to other objects, for one that is changed. Other programs can
/// draw from the same dictionary, which stays as it is.</summary>
sealed class ResourceNames(PdfFile.PlannedObjects objects,object? shared)
{
    readonly HashSet<string> own = [];

    /// <summary>The changed dictionary.</summary>
    internal Dict Entries { get; } = ObjectPlan.Copy(objects.Dictionary(shared));

    internal bool Changed => own.Count != 0;

    Dict Names(string category)
    {
        if (own.Add(category)) Entries[category] = ObjectPlan.Copy(objects.Dictionary(Entries.Get(category)));
        // 14.2. Who still says for old printers what a program needs would have to say more now.
        if (Entries.ContainsKey("ProcSet")) Entries["ProcSet"] = new object[] { "PDF","Text","ImageB","ImageC","ImageI" };
        return (Dict)Entries[category]!;
    }

    /// <summary>What a name stands for.</summary>
    internal object? Get(string category,string name) => objects.Dictionary(Entries.Get(category))?.Get(name);

    /// <summary>The name of a resource, which is given one if it has none yet. It is written as programs write it.</summary>
    internal string Use(string category,object value,string prefix)
    {
        foreach (var (known,item) in objects.Dictionary(Entries.Get(category)) ?? [])
            if (Equals(item,value) || value is Reference a && item is Reference b && objects.Final(a) == objects.Final(b)) return PdfFile.PdfName(known);
        var names = Names(category);
        int number = 1;
        string name;
        do name = prefix+number++.ToString(CultureInfo.InvariantCulture); while (names.ContainsKey(name));
        names[name] = value;
        return PdfFile.PdfName(name);
    }

    internal void Drop(string category,string name)
    {
        if (objects.Dictionary(Entries.Get(category))?.ContainsKey(name) != true) return;
        var names = Names(category);
        names.Remove(name);
        if (names.Count == 0) Entries.Remove(category);
    }
}
