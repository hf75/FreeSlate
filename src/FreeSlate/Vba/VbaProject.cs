namespace FreeSlate.Vba;

/// <summary>
/// A project in Visual Basic for Applications: the modules of a workbook's macros, as the user writes them in Office's editor,
/// and what they refer to. One that a program makes holds nothing at first.
/// </summary>
public sealed partial class VbaProject
{
    readonly List<VbaModule> modules = [];
    readonly List<VbaReference> references = [];

    public VbaProject(string name = "VBAProject") => Name = name;

    /// <summary>The name by which its own modules and other projects call the project.</summary>
    public string Name { get; set; }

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
    /// <exception cref="InvalidOperationException">There is one of the name.</exception>
    public VbaModule Add(VbaModuleKind kind, string name, string code = "")
    {
        ArgumentException.ThrowIfNullOrEmpty(name);
        if (this[name] != null)
            throw new InvalidOperationException($"The project has a module {name}.");
        var module = new VbaModule(this, kind, name, code);
        modules.Add(module);
        return module;
    }

    /// <summary>Takes a module out of the project.</summary>
    public void Remove(VbaModule module) => modules.Remove(module);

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
    string code;

    internal VbaModule(VbaProject project, VbaModuleKind kind, string name, string code) => (Project, Kind, Name, this.code) = (project, kind, name, code);

    public VbaProject Project { get; }

    public VbaModuleKind Kind { get; }

    /// <summary>Its name: for the module behind a sheet the sheet's code name.</summary>
    public string Name { get; internal set; }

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

    partial void Changed();

    public override string ToString() => Name;
}

/// <summary>A library or another project a project refers to.</summary>
/// <param name="Name">The name its members are called by ("Office", "Scripting").</param>
/// <param name="Id">What the file says to find it: identifier, version and path of the library, or the path of the project.</param>
public sealed record VbaReference(string Name, string Id);
