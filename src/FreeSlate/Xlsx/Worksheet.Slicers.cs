using FreeSlate.Xlsx.Slicers;

namespace FreeSlate.Xlsx;

public sealed partial class Worksheet
{
    /// <summary>The slicers on the sheet, in the order of the file.</summary>
    public IReadOnlyList<Slicer> Slicers => Shown("slicer", "slicers", (part, element) => new Slicer(this, part, element));

    /// <summary>The timelines on the sheet, in the order of the file.</summary>
    public IReadOnlyList<Timeline> Timelines => Shown("timeline", "timelines", (part, element) => new Timeline(this, part, element));

    /// <summary>The slicer of a name on the sheet (letters in either case); null where there is none.</summary>
    public Slicer? Slicer(string name) => Slicers.FirstOrDefault(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>The timeline of a name on the sheet (letters in either case); null where there is none.</summary>
    public Timeline? Timeline(string name) => Timelines.FirstOrDefault(t => string.Equals(t.Name, name, StringComparison.OrdinalIgnoreCase));

    List<T> Shown<T>(string kind, string root, Func<string, System.Xml.Linq.XElement, T> make)
    {
        var list = new List<T>();
        if (Part == null)
            return list;
        foreach (var relationship in Workbook.Package.Relationships(Part))
        {
            if (!relationship.Is(kind) || relationship.External || SlicerMarkup.Read(Workbook, relationship.Target, root) is not { } parent)
                continue;
            foreach (var element in parent.Children(kind))
                list.Add(make(relationship.Target, element));
        }
        return list;
    }
}
