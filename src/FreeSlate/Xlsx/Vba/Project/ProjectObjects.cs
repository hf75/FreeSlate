using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// An object of the library "VBIDE", through which macros read and write the projects of macros. Excel gives none of them unless the user trusts such access ("Trust access to the VBA project object model"), and neither does the
/// engine unless the program does (<see cref="ExcelApplication.TrustsProjects"/>). So Excel could be asked only how it refuses; what the objects do follows Microsoft's public documentation, and where that is silent the comments
/// say what was decided.
/// </summary>
abstract class ProjectPart(Workbook book) : BookPart(book)
{
    /// <summary>Error 50289: the project is locked for viewing.</summary>
    public static VbaException Locked() => new(50289, "Can't perform operation since the project is protected.");

    /// <summary>Error 32813: something else of the project has the name.</summary>
    public static VbaException NameTaken() => new(32813, "Name conflicts with existing module, project, or object library.");

    public VbaProject Macros => Excel.ProjectFor(Book);

    /// <summary>The project, where its modules may be seen.</summary>
    protected VbaProject Open => Macros is { IsLocked: false } project ? project : throw Locked();

    /// <summary>Gives a module or a project a name.</summary>
    protected static void Named(Func<string> name, Action<string> rename, VbaValue value)
    {
        var text = value.ToText();
        if (text == name())
            return;
        try
        {
            rename(text);
        }
        catch (InvalidOperationException e)
        {
            throw e.Message.Contains("already", StringComparison.Ordinal) ? NameTaken() : ExcelErrors.Failed(e.Message);
        }
    }
}

/// <summary>The project of a workbook: what macros know as Workbook.VBProject.</summary>
sealed class ProjectObject(Workbook book) : ProjectPart(book)
{
    public static readonly VbaType Described = VbaType.Of<ProjectObject>("VBProject", t =>
    {
        t.Property("Name As String", o => o.Macros.Name, (o, value) =>
        {
            Named(() => o.Macros.Name, name => o.Macros.Name = name, value);
            o.Excel.ProjectChanged(o.Book);
        });
        t.Property("Description As String", o => o.Macros.Description, (o, value) => o.Change(p => p.Description = value.ToText()));
        t.Property("HelpFile As String", o => o.Macros.HelpFile, (o, value) => o.Change(p => p.HelpFile = value.ToText()));
        t.Property("HelpContextID As Long", o => o.Macros.HelpContextId, (o, value) => o.Change(p => p.HelpContextId = value.ToInt32()));
        t.Get("Type As vbext_ProjectType", _ => 100);
        t.Get("Protection As vbext_ProjectProtection", o => o.Macros.IsLocked ? 1 : 0);
        // It runs while one of its procedures does, else it is being designed.
        t.Get("Mode As vbext_VBAMode", o => o.Excel.Machine(o.Book) is { IsRunning: true } ? 0 : 2);
        t.Get("Saved As Boolean", o => o.Book.Saved || !o.Macros.IsChanged);
        // The file of the workbook; error 76 where it has none.
        t.Get("FileName As String", o => o.Book.FileName ?? throw new VbaException(76));
        t.Property("BuildFileName As String", o => o.Macros.Name + ".dll", (_, _) => throw new VbaException(VbaErrors.CannotSetProperty));
        t.Get("VBComponents As VBComponents", o => new ComponentsObject(o.Book) is var all && o.Open != null ? all : VbaValue.Nothing);
        t.Get("References As References", o => new ReferencesObject(o.Book));
        t.Get("Collection As VBProjects", o => new ProjectsObject(o.Excel));
        t.Get("VBE As VBE", o => new EditorObject(o.Excel));
        t.Refused("SaveAs, MakeCompiledFile", "is for projects that stand alone, which a workbook's does not");
        t.Get("Application As Object", o => o.Excel.Object);
        t.Get("Parent As Object", o => new WorkbookObject(o.Book));
        t.Hide("Application, Parent");
    });

    public override VbaType Type => Described;

    public override object Identity => (Origin, "VBProject");

    void Change(Action<VbaProject> change)
    {
        change(Macros);
        Excel.ProjectChanged(Book);
    }
}

/// <summary>The projects of the open workbooks (VBE.VBProjects).</summary>
sealed class ProjectsObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<ProjectsObject>("VBProjects", t =>
    {
        t.Get("Count As Long", o => o.Excel.AllBooks.Count);
        t.Get("Item(index) As VBProject", (o, a) => o.Find(a[0]));
        t.Default("Item");
        t.Each(o => o.Excel.AllBooks.Select(b => new ProjectObject(b)));
        t.Get("VBE As VBE", o => new EditorObject(o.Excel));
        t.Get("Parent As VBE", o => new EditorObject(o.Excel));
        t.Refused("Add, Remove, Open", "is for projects that stand alone, which no workbook's does");
    });

    public override VbaType Type => Described;

    VbaObject Find(VbaValue index)
    {
        var books = Excel.AllBooks;
        return new ProjectObject(books[ArgumentReading.Place(index, books.Count, i => Excel.ProjectFor(books[i]).Name) is >= 0 and var place ? place : throw ExcelErrors.OutOfRange()]);
    }
}

/// <summary>The modules of a project (VBProject.VBComponents).</summary>
sealed class ComponentsObject(Workbook book) : ProjectPart(book)
{
    public static readonly VbaType Described = VbaType.Of<ComponentsObject>("VBComponents", t =>
    {
        t.Get("Count As Long", o => o.Open.Modules.Count);
        t.Get("Item(index) As VBComponent", (o, a) => o.Find(a[0]));
        t.Default("Item");
        t.Each(o => o.Open.Modules.ToArray().Select(m => new ComponentObject(o.Book, m)));
        t.Get("Parent As VBProject", o => new ProjectObject(o.Book));
        t.Get("VBE As VBE", o => new EditorObject(o.Excel));
        t.Method("Add(ComponentType As vbext_ComponentType) As VBComponent", (o, a) => o.Add(a[0].ToInt32()));
        t.Method("Import(FileName As String) As VBComponent", (o, a) => o.Import(ExcelApplication.PathOf(a, a[0].ToText())));
        t.Method("Remove(VBComponent As VBComponent)", (o, a) => o.Remove(a.Object<ComponentObject>(0) ?? throw ExcelErrors.Invalid()));
        t.Refused("AddCustom, AddMTDesigner", "needs a designer of another program");
    });

    public override VbaType Type => Described;

    public override object Identity => (Origin, "VBComponents");

    VbaObject Find(VbaValue index)
    {
        var modules = Open.Modules;
        return new ComponentObject(Book, modules[ArgumentReading.Place(index, modules.Count, i => modules[i].Name) is >= 0 and var place ? place : throw ExcelErrors.OutOfRange()]);
    }

    /// <summary>A new module with the name the editor gives it: its kind in the language of Excel and the first number that is free.</summary>
    VbaObject Add(int type)
    {
        var german = Book.Culture.Name.StartsWith("de", StringComparison.OrdinalIgnoreCase);
        var (kind, word) = type switch
        {
            1 => (VbaModuleKind.Standard, german ? "Modul" : "Module"),
            2 => (VbaModuleKind.Class, german ? "Klasse" : "Class"),
            3 => (VbaModuleKind.Form, "UserForm"),
            _ => throw ExcelErrors.Invalid(),
        };
        var project = Open;
        var module = project.Add(kind, project.FreeName(word, _ => false));
        Excel.ProjectChanged(Book);
        return new ComponentObject(Book, module);
    }

    VbaObject Import(string path)
    {
        var project = Open;
        var content = Excel.FileNeeded(path);
        byte[]? binary = null;
        if (path.EndsWith(".frm", StringComparison.OrdinalIgnoreCase) && path[..^4] + ".frx" is var second && Excel.HasFile(second))
            binary = Excel.FileNeeded(second);
        try
        {
            var module = project.Import(new VbaModuleFile(path[(path.LastIndexOfAny(['\\', '/']) + 1)..], content, binary));
            Excel.ProjectChanged(Book);
            return new ComponentObject(Book, module);
        }
        catch (InvalidDataException e)
        {
            throw ExcelErrors.Failed(e.Message);
        }
    }

    /// <summary>The modules behind the workbook and its sheets go with these alone: error 5.</summary>
    void Remove(ComponentObject component)
    {
        if (component.Module.Kind == VbaModuleKind.Document || !Open.Modules.Contains(component.Module))
            throw ExcelErrors.Invalid();
        Open.Remove(component.Module);
        Excel.ProjectChanged(Book);
    }
}

/// <summary>A module of a project (VBComponent).</summary>
sealed class ComponentObject(Workbook book, VbaModule module) : ProjectPart(book)
{
    public static readonly VbaType Described = VbaType.Of<ComponentObject>("VBComponent", t =>
    {
        // The name of a module behind a sheet is the sheet's code name, which changes with it.
        t.Property("Name As String", o => o.Module.Name, (o, value) => o.Rename(value));
        t.Get("Type As vbext_ComponentType", o => o.Module.Kind switch { VbaModuleKind.Standard => 1, VbaModuleKind.Class => 2, VbaModuleKind.Form => 3, _ => 100 });
        t.Get("CodeModule As CodeModule", o => new CodeModuleObject(o.Book, o.Module));
        // Only dialogs are designed.
        t.Get("Designer As Object", o => o.Module.Kind == VbaModuleKind.Form ? o.Excel.DesignerOf(o.Book, o.Form).Root : VbaValue.Nothing);
        t.Get("HasOpenDesigner As Boolean", _ => false);
        t.Get("DesignerID As String", o => o.Module.Kind == VbaModuleKind.Form ? "Forms.Form" : "");
        t.Get("Properties As Properties", o => new ComponentPropertiesObject(o.Book, o));
        t.Get("Saved As Boolean", o => o.Book.Saved || !o.Macros.IsChanged);
        t.Get("Collection As VBComponents", o => new ComponentsObject(o.Book));
        t.Get("VBE As VBE", o => new EditorObject(o.Excel));
        t.Method("Export(FileName As String)", (o, a) => o.Export(ExcelApplication.PathOf(a, a[0].ToText())));
        t.Method("Activate", o => o.Excel.ShownModule = (o.Book, o.Module));
        t.Method("DesignerWindow As Window", o => new EditorWindowObject(o.Excel, 1, o.Module));
        t.Harmless("Activate, DesignerWindow");
    });

    readonly VbaModule module = module;

    /// <exception cref="VbaException">The module was taken out of the project.</exception>
    public VbaModule Module => Open.Modules.Contains(module) ? module : throw ExcelErrors.Gone();

    /// <summary>The dialog of the module.</summary>
    public VbaForm Form
    {
        get
        {
            try
            {
                return Module.Form ?? throw ExcelErrors.Failed();
            }
            catch (InvalidDataException e)
            {
                throw ExcelErrors.Failed(e.Message);
            }
        }
    }

    public override VbaType Type => Described;

    public override object Identity => module;

    public void Rename(VbaValue value)
    {
        Named(() => Module.Name, name => Module.Name = name, value);
        Excel.ProjectChanged(Book);
    }

    /// <summary>Writes the module into a file, and the controls of a dialog into a second one beside it. A file that is there is replaced (decided: the documentation speaks of an error, macros count on it).</summary>
    void Export(string path)
    {
        var file = Module.Export();
        if (file.Binary != null)
        {
            var second = path.LastIndexOf('.') is var dot && dot > path.LastIndexOfAny(['\\', '/']) ? path[..dot] + ".frx" : path + ".frx";
            Excel.WriteNew(second, file.Binary);
            // The text names the file beside it.
            var encoding = Module.Project.Encoding;
            var text = encoding.GetString(file.Content).Replace($"\"{Module.Name}.frx\":", $"\"{second[(second.LastIndexOfAny(['\\', '/']) + 1)..]}\":", StringComparison.Ordinal);
            file = file with { Content = encoding.GetBytes(text) };
        }
        Excel.WriteNew(path, file.Content);
    }
}
