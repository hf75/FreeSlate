using System.Globalization;
using FreeSlate.Vba;
using FreeSlate.Vba.Library;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What a project refers to (VBProject.References): the language, Excel itself, and what its file names beside.</summary>
sealed class ReferencesObject(Workbook book) : ProjectPart(book)
{
    public static readonly VbaType Described = VbaType.Of<ReferencesObject>("References", t =>
    {
        t.Get("Count As Long", o => o.All.Count);
        t.Get("Item(index) As Reference", (o, a) => o.Find(a[0]));
        t.Default("Item");
        t.Each(o => o.All);
        t.Get("Parent As VBProject", o => new ProjectObject(o.Book));
        t.Get("VBE As VBE", o => new EditorObject(o.Excel));
        t.Method("AddFromGuid(Guid As String, Major As Long, Minor As Long) As Reference", (o, a) => o.AddAsync(a, Known(a[0].ToText(), a[1].ToInt32(), a[2].ToInt32())));
        t.Method("AddFromFile(FileName As String) As Reference", (o, a) => o.AddAsync(a, o.OfFile(ExcelApplication.PathOf(a, a[0].ToText()))));
        t.Method("Remove(Reference As Reference)", (o, a) => o.RemoveAsync(a, a.Object<ReferenceObject>(0) ?? throw ExcelErrors.Invalid()));
        t.Raises("ItemAdded, ItemRemoved");
    });

    /// <summary>The libraries a machine brings, and those of Office's programs, by the identifiers their makers gave them; what a project can be told to refer to by number.</summary>
    static readonly (string Name, Guid Id, int Major, int Minor, string Title)[] libraries =
    [
        ("stdole", new("00020430-0000-0000-C000-000000000046"), 2, 0, "OLE Automation"),
        ("Office", new("2DF8D04C-5BFA-101B-BDE5-00AA0044DE52"), 2, 8, "Microsoft Office 16.0 Object Library"),
        ("Scripting", new("420B2830-E718-11CF-893D-00A0C9054228"), 1, 0, "Microsoft Scripting Runtime"),
        ("VBIDE", new("0002E157-0000-0000-C000-000000000046"), 5, 3, "Microsoft Visual Basic for Applications Extensibility 5.3"),
        ("VBScript_RegExp_55", new("3F4DACA7-160D-11D2-A8E9-00104B365C9F"), 5, 5, "Microsoft VBScript Regular Expressions 5.5"),
        ("MSForms", new("0D452EE1-E08F-101A-852E-02608C4D0BB4"), 2, 0, "Microsoft Forms 2.0 Object Library"),
        ("ADODB", new("B691E011-1797-432E-907A-4D8C69339129"), 6, 1, "Microsoft ActiveX Data Objects 6.1 Library"),
        ("mscorlib", new("BED7F4EA-1A96-11D2-8F08-00A0C9A6186D"), 2, 4, "mscorlib.dll"),
    ];

    /// <summary>What every project has, though its file may not say so.</summary>
    static readonly VbaReference Language = VbaReference.To("VBA", new("000204EF-0000-0000-C000-000000000046"), 4, 2, "Visual Basic For Applications"),
        Program = VbaReference.To("Excel", new("00020813-0000-0000-C000-000000000046"), 1, 9, "Microsoft Excel 16.0 Object Library");

    public override VbaType Type => Described;

    public override object Identity => (Origin, "References");

    IReadOnlyList<ReferenceObject> All => [.. new[] { Language, Program }.Concat(Macros.References.Where(r => r.Name is not ("VBA" or "Excel"))).Select(r => new ReferenceObject(Book, r, r == Language || r == Program))];

    /// <summary>The library of a name where a machine brings it, or it is one of the application's own.</summary>
    public static bool IsKnown(string name) => libraries.Any(l => l.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) || name.Equals("RefEdit", StringComparison.OrdinalIgnoreCase) || VbaStandard.FindReferenced(name) != null;

    ReferenceObject Find(VbaValue index)
    {
        var all = All;
        return all[ArgumentReading.Place(index, all.Count, i => all[i].Reference.Name) is >= 0 and var place ? place : throw ExcelErrors.OutOfRange()];
    }

    /// <summary>A library by its identifier: one there is none of here is not registered, as on a computer that has not installed it.</summary>
    static VbaReference Known(string id, int major, int minor)
    {
        if (!Guid.TryParse(id, out var guid))
            throw new VbaException(-2147319779, "Object library not registered.");
        var found = Array.Find(libraries, l => l.Id == guid);
        if (found.Name == null)
            throw new VbaException(-2147319779, "Object library not registered.");
        return VbaReference.To(found.Name, guid, major > 0 ? major : found.Major, major > 0 ? minor : found.Minor, found.Title);
    }

    /// <summary>The project of another workbook by its file; the libraries of files cannot be read here: error 48, as for a file that is none.</summary>
    VbaReference OfFile(string path)
    {
        var name = path[(path.LastIndexOfAny(['\\', '/']) + 1)..];
        if (Excel.AllBooks.FirstOrDefault(b => string.Equals(b.FileName, path, StringComparison.OrdinalIgnoreCase)) is { } open)
            return VbaReference.ToProject(Excel.ProjectFor(open).Name, path);
        if (path.LastIndexOf('.') is >= 0 and var dot && path[dot..].ToLowerInvariant() is ".xlsm" or ".xlam" or ".xlsb" or ".xls" or ".xla" or ".xltm")
        {
            return VbaReference.ToProject(Excel.Read(path, null, null, "Open").Macros?.Name ?? throw new VbaException(48), path);
        }
        throw Array.Find(libraries, l => l.Title.Equals(name, StringComparison.OrdinalIgnoreCase)).Name != null ? NameTaken() : new VbaException(48);
    }

    async ValueTask<VbaValue> AddAsync(VbaArguments a, VbaReference reference)
    {
        var project = Open;
        if (All.Any(r => r.Reference.Name.Equals(reference.Name, StringComparison.OrdinalIgnoreCase)) || project.Name.Equals(reference.Name, StringComparison.OrdinalIgnoreCase) || project[reference.Name] != null)
            throw NameTaken();
        project.AddReference(reference);
        Excel.ProjectChanged(Book);
        var added = new ReferenceObject(Book, reference, false);
        await a.Machine.RaiseAsync(this, "ItemAdded", added);
        await TellAsync("ItemAdded", added);
        return added;
    }

    async ValueTask RemoveAsync(VbaArguments a, ReferenceObject reference)
    {
        if (reference.IsBuiltIn || !Open.References.Contains(reference.Reference))
            throw ExcelErrors.Invalid();
        Open.RemoveReference(reference.Reference);
        Excel.ProjectChanged(Book);
        await a.Machine.RaiseAsync(this, "ItemRemoved", reference);
        await TellAsync("ItemRemoved", reference);
    }

    /// <summary>Tells those that listen by the editor (VBE.Events.ReferencesEvents): to this project, and to all.</summary>
    async ValueTask TellAsync(string what, VbaValue reference)
    {
        await Excel.RaiseAsync(new ReferencesEventsObject(Excel, Book), what, reference);
        await Excel.RaiseAsync(new ReferencesEventsObject(Excel, null), what, reference);
    }
}

/// <summary>A library or a project another one refers to.</summary>
sealed class ReferenceObject(Workbook book, VbaReference reference, bool isBuiltIn) : ProjectPart(book)
{
    public static readonly VbaType Described = VbaType.Of<ReferenceObject>("Reference", t =>
    {
        t.Get("Name As String", o => o.Reference.Name);
        t.Get("Description As String", o => o.Reference.Kind == VbaReferenceKind.Project ? "" : o.Reference.Title);
        t.Get("FullPath As String", o => o.Reference.Path);
        t.Get("Guid As String", o => o.Reference.Kind == VbaReferenceKind.Project ? "" : o.Reference.Library.ToString("B", CultureInfo.InvariantCulture).ToUpperInvariant());
        t.Get("Major As Long", o => o.Reference.Version.Major);
        t.Get("Minor As Long", o => o.Reference.Version.Minor);
        t.Get("BuiltIn As Boolean", o => o.IsBuiltIn);
        // Missing is what programs here do not know either: a library no machine has, a workbook that is not open and whose file is gone.
        t.Get("IsBroken As Boolean", o => !o.IsBuiltIn && (o.Reference.Kind == VbaReferenceKind.Project ? !o.HasProject : !ReferencesObject.IsKnown(o.Reference.Name)));
        t.Get("Type As vbext_RefKind", o => o.Reference.Kind == VbaReferenceKind.Project ? 1 : 0);
        t.Get("Collection As References", o => new ReferencesObject(o.Book));
        t.Get("VBE As VBE", o => new EditorObject(o.Excel));
    });

    public VbaReference Reference => reference;

    public bool IsBuiltIn => isBuiltIn;

    public override VbaType Type => Described;

    public override object Identity => (Origin, reference);

    bool HasProject => Excel.AllBooks.Any(b => string.Equals(b.FileName, reference.Path, StringComparison.OrdinalIgnoreCase)) || Excel.Machine(Book) is { } machine && machine.Host.Files?.Find(reference.Path) is { IsFolder: false };
}
