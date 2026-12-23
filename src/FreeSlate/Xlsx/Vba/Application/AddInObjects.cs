using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>AddIns: the add-ins macros or the program put on the list (<see cref="ExcelApplication.AddAddIn"/>); AddIns2: also the add-ins that are open without being on it.</summary>
sealed class AddInsObject(ExcelApplication excel, bool withOpen) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<AddInsObject>("AddIns", Describe);

    public static readonly VbaType DescribedToo = VbaType.Of<AddInsObject>("AddIns2", Describe);

    static void Describe(VbaTypeBuilder<AddInsObject> t)
    {
        t.Collection("AddIn", o => o.All.Count, (o, index) => o.Find(index));
        t.Method("Add(Filename As String, [CopyFile]) As AddIn", (o, a) =>
        {
            var path = ExcelApplication.PathOf(a, a[0].ToText());
            o.Excel.AddAddIn(path);
            return new AddInObject(o.Excel, o.Excel.Know(path));
        });
        t.Inherits(Shared);
    }

    IReadOnlyList<ExcelApplication.KnownAddIn> All => withOpen ? Excel.AddInsOpen : Excel.AddInList;

    /// <summary>An add-in is found by its title, as the dialog for add-ins shows it, or by the name of its file; 9 for none (measured).</summary>
    VbaValue Find(VbaValue index)
    {
        var all = All;
        var place = ArgumentReading.Place(index, all.Count, i => new AddInObject(Excel, all[i]).Title);
        if (place < 0)
            place = ArgumentReading.Place(index, all.Count, i => new AddInObject(Excel, all[i]).FileName);
        return place >= 0 ? new AddInObject(Excel, all[place]) : throw ExcelErrors.OutOfRange();
    }

    public override VbaType Type => withOpen ? DescribedToo : Described;
}

/// <summary>AddIn: a workbook of functions and macros that can be installed.</summary>
sealed class AddInObject(ExcelApplication excel, ExcelApplication.KnownAddIn known) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<AddInObject>("AddIn", t =>
    {
        t.Get("Name As String", o => o.FileName);
        t.Get("FullName As String", o => o.Known.Path);
        t.Get("Path As String", o => o.Known.Path[..Math.Max(0, o.Known.Path.LastIndexOfAny(['\\', '/']))]);
        t.Property("Installed As Boolean", o => o.Excel.OpenAddIn(o.Known) != null, async (o, value) => await o.Excel.InstallAsync(o.Known, value.ToBoolean()));
        t.Get("IsOpen As Boolean", o => o.Excel.OpenAddIn(o.Known) != null);
        t.Get("Title As String", o => o.Title);
        t.Get("Author As String", o => o.Excel.PropertiesOf(o.Known)?.Author ?? "");
        t.Get("Comments As String", o => o.Excel.PropertiesOf(o.Known)?.Comments ?? "");
        t.Get("Keywords As String", o => o.Excel.PropertiesOf(o.Known)?.Keywords ?? "");
        t.Get("Subject As String", o => o.Excel.PropertiesOf(o.Known)?.Subject ?? "");
        // Those of other programs have them, of which there are none here.
        t.Get("progID As String", _ => "");
        t.Get("CLSID As String", _ => "");
        t.Inherits(Shared);
    });

    ExcelApplication.KnownAddIn Known => known;

    public string FileName => known.Path[(known.Path.LastIndexOfAny(['\\', '/']) + 1)..];

    /// <summary>The title its author gave it, else the name of the file without its extension.</summary>
    public string Title => Excel.PropertiesOf(known)?.Title is { Length: > 0 } title ? title : FileName.LastIndexOf('.') is > 0 and var end ? FileName[..end] : FileName;

    public override VbaType Type => Described;

    public override object Identity => known;
}

/// <summary>COMAddIns: add-ins that are programs of their own, of which there is never one here.</summary>
sealed class ComAddInsObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<ComAddInsObject>("COMAddIns", t =>
    {
        t.Get("Count As Long", _ => 0);
        t.Method("Item(Index) As COMAddIn", (_, _) => throw ExcelErrors.OutOfRange());
        t.Default("Item");
        t.Each(_ => Array.Empty<VbaValue>());
        t.Method("Update", _ => { });
        t.Method("SetAppModal(varfModal As Boolean)", (_, _) => { });
        t.Harmless("Update, SetAppModal");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}
