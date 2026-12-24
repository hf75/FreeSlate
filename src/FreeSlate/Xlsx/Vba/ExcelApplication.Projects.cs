using FreeSlate.Vba;
using FreeSlate.Vba.Dialogs;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// Macros that read and write macros (VBProject, VBE), where the program trusts them (TrustsProjects).
public sealed partial class ExcelApplication
{
    static partial void MakeProject(Workbook book, ref VbaObject? project) => project = new ProjectObject(book);

    static partial void MakeEditor(ExcelApplication excel, ref VbaObject? editor) => editor = new EditorObject(excel);

    /// <summary>
    /// The project of a workbook as an object needs it: Excel has one for every workbook, with a module behind the workbook and each sheet. One without macros gets it when a macro asks for it.
    /// </summary>
    internal VbaProject ProjectFor(Workbook book)
    {
        if (book.Macros is { } project && book.Module != null && book.Sheets.All(s => s.Module != null || s.Kind is not (SheetKind.Worksheet or SheetKind.Chart)))
            return project;
        project = book.AddMacros();
        ProjectChanged(book);
        return project;
    }

    /// <summary>
    /// A macro changed the project of a workbook. What is called from now on finds the modules as they are, also while something of the project runs.
    /// </summary>
    internal void ProjectChanged(Workbook book)
    {
        book.Saved = false;
        var known = Find(book);
        if (known.Machine is { } machine && machine.Project == book.Macros)
        {
            // The modules of sheets that came since the machine was made belong to them.
            if (book.CodeName is { } name)
                machine.Know(name, new WorkbookObject(book));
            foreach (var sheet in book.Sheets)
            {
                if (sheet.CodeName is { } code)
                    machine.Know(code, ObjectOf(sheet));
            }
            KnowProjects(machine);
            machine.TakeChanges();
        }
        // Workbooks macros made themselves may run what macros wrote into them; those of files as their files may.
        if (running > 0 && book.FileName == null && book.Macros != null)
            known.AllowsMacros = true;
        FunctionsChanged();
    }

    /// <summary>The editor asked last, which knows the names of all libraries.</summary>
    (VbaMachine Machine, VbaEditor Editor)? editor;

    /// <summary>What writes the lines of a project's modules as the editor of Office does.</summary>
    internal VbaEditor EditorOf(Workbook book)
    {
        var machine = MachineOf(Find(book)) ?? throw ExcelErrors.Failed();
        if (editor is not { } known || known.Machine != machine)
            editor = known = (machine, new VbaEditor(machine));
        return known.Editor;
    }

    /// <summary>The modules Modules.Add made while the workbooks were open.</summary>
    internal List<(Workbook Book, VbaModule Module)> AddedModules { get; } = [];

    /// <summary>Those of a workbook that are still there.</summary>
    internal List<VbaModule> ModulesOf(Workbook book) => [.. AddedModules.Where(m => m.Book == book && book.Macros?.Modules.Contains(m.Module) == true).Select(m => m.Module)];

    /// <summary>The designer of a dialog.</summary>
    internal Dialog DesignerOf(Workbook book, VbaForm design) => Dialog.Designer((MachineOf(Find(book)) ?? throw ExcelErrors.Failed()).Dialogs, design);

    /// <summary>The module whose text was shown last (CodePane.Show, VBComponent.Activate); a program may bring it to its own editor.</summary>
    internal (Workbook Book, VbaModule Module)? ShownModule { get; set; }

    /// <summary>The project macros choose as the one in front (VBE.ActiveVBProject); that of the workbook in front where they chose none.</summary>
    internal Workbook? ChosenProject { get; set; }

    /// <summary>Reads a file of the host for what a macro imports.</summary>
    /// <exception cref="VbaException">Error 53: there is no such file; error 70: macros may use no files here.</exception>
    internal byte[] FileNeeded(string path) => FileOf(path) ?? throw new VbaException(53);

    /// <summary>The same for an object that belongs to no workbook.</summary>
    internal static byte[] FileNeeded(VbaArguments a, string path) => a.Host.Files is { } files && files.Find(path) is { IsFolder: false } ? BytesOf(files, path) : throw new VbaException(53);

    internal void WriteNew(string path, byte[] bytes) => Write(FilesNeeded(), path, bytes);

    /// <summary>The files of the host have one of the path.</summary>
    internal bool HasFile(string path) => FilesNeeded().Find(path) is { IsFolder: false };

    /// <summary>The workbooks in the order they were opened, add-ins too: each has a project.</summary>
    internal IReadOnlyList<Workbook> AllBooks => [.. opened.Select(o => o.Book)];
}
