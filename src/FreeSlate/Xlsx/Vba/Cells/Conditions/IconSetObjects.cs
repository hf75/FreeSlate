using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The sets of icons of conditional formats: their numbers and names, and which of Excel's icons each has, the one for the least values first.</summary>
static class Icons
{
    /// <summary>The sets in the order of their numbers from 1 (XlIconSet), each with its name in files and the numbers of its icons (XlIcon).</summary>
    static readonly (string Name, int[] Icons)[] Sets =
    [
        ("3Arrows", [3, 2, 1]), ("3ArrowsGray", [6, 5, 4]), ("3Flags", [9, 8, 7]), ("3TrafficLights1", [12, 11, 10]), ("3TrafficLights2", [16, 15, 14]), ("3Signs", [18, 17, 10]),
        ("3Symbols", [21, 20, 19]), ("3Symbols2", [24, 23, 22]), ("4Arrows", [3, 26, 25, 1]), ("4ArrowsGray", [6, 28, 27, 4]), ("4RedToBlack", [32, 31, 30, 29]), ("4Rating", [38, 39, 40, 41]),
        ("4TrafficLights", [13, 12, 11, 10]), ("5Arrows", [3, 26, 2, 25, 1]), ("5ArrowsGray", [6, 28, 5, 27, 4]), ("5Rating", [37, 38, 39, 40, 41]), ("5Quarters", [36, 35, 34, 33, 32]),
        ("3Stars", [44, 43, 42]), ("3Triangles", [47, 46, 45]), ("5Boxes", [52, 51, 50, 49, 48]),
    ];

    public static int Count => Sets.Length;

    /// <summary>The name of a set in files, by its number from 1.</summary>
    public static string Name(int id) => Sets[id - 1].Name;

    /// <summary>The number of a set, from 1; -1 (xlCustomSet) for a name that is none.</summary>
    public static int Id(string name) => Array.FindIndex(Sets, s => s.Name == name) is >= 0 and var place ? place + 1 : -1;

    /// <summary>How many icons a set has.</summary>
    public static int Size(string name) => Id(name) is > 0 and var id ? Sets[id - 1].Icons.Length : 0;

    /// <summary>The number Excel's constants have for an icon of a set, counted from 1; -1 (xlIconNoCellIcon) where there is none.</summary>
    public static int Number(string name, int icon) => Id(name) is > 0 and var id && icon >= 1 && icon <= Sets[id - 1].Icons.Length ? Sets[id - 1].Icons[icon - 1] : -1;

    /// <summary>A set and the place in it, from 1, that have an icon of Excel's constants; null where there is none.</summary>
    public static (string Set, int Number)? Find(int number)
    {
        foreach (var (name, icons) in Sets)
        {
            if (Array.IndexOf(icons, number) is >= 0 and var place)
                return (name, place + 1);
        }
        return null;
    }
}

/// <summary>The sets of icons there are (Workbook.IconSets).</summary>
sealed class IconSetsObject(Workbook book) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<IconSetsObject>("IconSets", t =>
    {
        t.Collection("Object", _ => Icons.Count, (o, index) => !index.IsText && index.ToInt32() is >= 1 and var id && id <= Icons.Count ? new IconSetObject(o.Book, Icons.Name(id)) : throw ExcelErrors.OutOfRange());
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>A set of icons.</summary>
/// <param name="name">Its name in files; empty for icons a rule picks one by one.</param>
/// <param name="picked">How many of those there are.</param>
sealed class IconSetObject(Workbook book, string name, int picked = 0) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<IconSetObject>("IconSet", t =>
    {
        // "rule.IconSet = book.IconSets(5)" gives a set by what it is worth, as every object given without Set is asked for: its number then. (What is described first says which arguments there are.)
        t.Get("_Default([Index])", (o, a) => o.At(a[0]));
        t.Collection("Icon", o => o.Name.Length == 0 ? o.Picked : Icons.Size(o.Name), (o, index) => o.At(index));
        t.Get("ID As XlIconSet", o => Icons.Id(o.Name));
        t.Inherits(Shared);
    });

    VbaValue At(VbaValue index) => index.IsMissing ? Icons.Id(name) : index.ToInt32() is >= 1 and var number && number <= Icons.Size(name) ? new IconObject(Book, name, number) : throw ExcelErrors.OutOfRange();

    /// <summary>Its name in files.</summary>
    public string Name => name;

    int Picked => picked;

    public override VbaType Type => Described;

    public override object Identity => (Origin, name);

    public override VbaObject? Parent => new IconSetsObject(Book);
}

/// <summary>An icon of a set.</summary>
sealed class IconObject(Workbook book, string set, int number) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<IconObject>("Icon", t =>
    {
        t.Get("Index As Long", o => o.Number);
        t.Inherits(Shared);
    });

    /// <summary>The name of its set in files.</summary>
    public string Set => set;

    /// <summary>Its place in the set, from 1, the one for the least values first.</summary>
    public int Number => number;

    public override VbaType Type => Described;

    public override object Identity => (Origin, set, number);

    public override VbaObject? Parent => new IconSetObject(Book, set);
}
