namespace FreeSlate.Vba;

/// <summary>
/// A project in Visual Basic for Applications: the modules of a workbook's macros, as the user writes them in Office's editor,
/// and what they refer to. One that a program makes holds nothing at first.
/// </summary>
public sealed partial class VbaProject
{
    readonly List<VbaModule> modules = [];
    readonly List<VbaReference> references = [];
    string name;

    public VbaProject(string name = "VBAProject") => this.name = Checked(name, this);

    /// <summary>The name by which its own modules and other projects call the project.</summary>
    /// <exception cref="InvalidOperationException">It is no name for a project, or one of its modules or libraries has it.</exception>
    public string Name
    {
        get => name;
        set => name = Checked(value, this);
    }

    /// <summary>What the user says about it.</summary>
    public string Description { get; set; } = "";

    /// <summary>The constants of conditional compilation set for the whole project, as its properties show them ("Trial = 1 : Level = 2").</summary>
    public string Constants { get; set; } = "";

    /// <summary>The modules, in the order of the file.</summary>
    public IReadOnlyList<VbaModule> Modules => modules;

    /// <summary>The libraries and other projects it refers to, beside those every project has.</summary>
    public IReadOnlyList<VbaReference> References => references;

    /// <summary>The module of a name (case does not count); null where there is none.</summary>
    public VbaModule? this[string name] => modules.Find(m => string.Equals(m.Name, name, StringComparison.OrdinalIgnoreCase));

    /// <summary>Adds a module.</summary>
    /// <exception cref="InvalidOperationException">It is no name for a module, or the project, one of its modules or libraries has it.</exception>
    public VbaModule Add(VbaModuleKind kind, string name, string code = "")
    {
        ArgumentNullException.ThrowIfNull(code);
        var module = new VbaModule(this, kind, Checked(name, null), code);
        modules.Add(module);
        if (kind == VbaModuleKind.Form)
            RefersToForms();
        return module;
    }

    /// <summary>Takes a module out of the project.</summary>
    /// <exception cref="InvalidOperationException">It is the one behind a sheet or the workbook, which goes with that.</exception>
    public void Remove(VbaModule module)
    {
        Removing(module);
        modules.Remove(module);
    }

    partial void Removing(VbaModule module);

    internal void Add(VbaReference reference) => references.Add(reference);
}

/// <summary>What a module of a project is.</summary>
public enum VbaModuleKind
{
    /// <summary>A module of procedures.</summary>
    Standard,

    /// <summary>A class.</summary>
    Class,

    /// <summary>The code behind the workbook or one of its sheets (a document of Word, a slide): a class with one object, which the file is.</summary>
    Document,

    /// <summary>The code behind a dialog the user designed (a UserForm).</summary>
    Form,
}

/// <summary>A module of a project: a name and the text of its code.</summary>
public sealed partial class VbaModule
{
    string name, code;

    internal VbaModule(VbaProject project, VbaModuleKind kind, string name, string code)
    {
        (Project, Kind, this.name, this.code, HasDefaultInstance) = (project, kind, name, code, kind is VbaModuleKind.Document or VbaModuleKind.Form);
        Made();
    }

    public VbaProject Project { get; }

    public VbaModuleKind Kind { get; }

    /// <summary>Its name: for the module behind a sheet the sheet's code name, which changes with it. Code that calls it keeps the old one, as in Office's editor.</summary>
    /// <exception cref="InvalidOperationException">It is no name for a module, or the project, another module or a library has it.</exception>
    public string Name
    {
        get => name;
        set => Rename(value);
    }

    /// <summary>
    /// The text of the module as Office's editor shows it, without the lines beginning with "Attribute VB_" that stand before it in the
    /// file, which say what the properties here do.
    /// </summary>
    public string Code
    {
        get => code;
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            code = value;
            Changed();
        }
    }

    /// <summary>
    /// Whether there is an object of the class that carries its name without anyone making one (Attribute VB_PredeclaredId): so it is
    /// for documents and dialogs.
    /// </summary>
    public bool HasDefaultInstance { get; set; }

    partial void Made();

    partial void Changed();

    public override string ToString() => Name;
}

/// <summary>A library or another project a project refers to.</summary>
/// <param name="Name">The name its members are called by ("Office", "Scripting").</param>
/// <param name="Id">What the file says to find it: identifier, version and path of the library, or the path of the project.</param>
public sealed partial record VbaReference(string Name, string Id);
