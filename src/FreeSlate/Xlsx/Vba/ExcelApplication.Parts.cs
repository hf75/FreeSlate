using System.Security;
using FreeSlate.Opc;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// The lists the application keeps beside its workbooks: files that were open lately, watched cells, corrections of what is typed, dialogs, add-ins.
public sealed partial class ExcelApplication
{
    /// <summary>The dialogs for files a macro has asked for, by their kind.</summary>
    internal Dictionary<int, FileDialogObject> FileDialogs { get; } = [];

    /// <summary>
    /// The files that were open lately, the last one first, as macros see them (Application.RecentFiles). Nothing is put there by itself: a program that wants macros to know them fills it.
    /// </summary>
    public IList<string> RecentFiles { get; } = [];

    /// <summary>The cells macros watch (Application.Watches), as the window for it shows them.</summary>
    public IReadOnlyList<(Worksheet Sheet, CellRef Cell)> Watches => [.. WatchedCells.Where(w => w.Exists && w.Areas.Count > 0).Select(w => (w.Sheet, w.Area.First))];

    /// <summary>The same as ranges, which follow their cells.</summary>
    internal List<RangeObject> WatchedCells { get; } = [];

    // ---- Corrections

    /// <summary>
    /// What is replaced while the user types, and by what (AutoCorrect.ReplacementList). Excel brings along long lists for each language, which are not copied here: only the signs all of them have. A program may use it for what is typed.
    /// </summary>
    public IDictionary<string, string> Corrections { get; } = new SortedDictionary<string, string>(StringComparer.OrdinalIgnoreCase) { ["(c)"] = "©", ["(r)"] = "®", ["(tm)"] = "™", ["..."] = "…" };

    bool extendsTables = true, fillsTables = true;

    /// <summary>AutoCorrect.AutoExpandListRange: whether a table takes in what is written beside it.</summary>
    internal bool ExtendsTables
    {
        get => extendsTables;
        set
        {
            extendsTables = value;
            foreach (var known in opened)
                known.Book.ExtendTables = value;
        }
    }

    /// <summary>AutoCorrect.AutoFillFormulasInLists: whether a formula written into a column of a table fills it.</summary>
    internal bool FillsTables
    {
        get => fillsTables;
        set
        {
            fillsTables = value;
            foreach (var known in opened)
                known.Book.FillTableFormulas = value;
        }
    }

    // ---- Add-ins

    /// <summary>An add-in the application knows: the path of its file, whether macros may take it for installed.</summary>
    internal sealed class KnownAddIn(string path)
    {
        public string Path { get; } = path;

        /// <summary>What its author wrote about it, once a macro asked, and when the file was written.</summary>
        public (DateTime Modified, DocumentProperties? Properties)? Read { get; set; }
    }

    /// <summary>What the author of an add-in wrote about it: of the open workbook, else of the file; null where that cannot be read.</summary>
    internal DocumentProperties? PropertiesOf(KnownAddIn known)
    {
        if (OpenAddIn(known) is { } open)
            return open.Properties;
        if (Host.Files is not { } files || files.Find(known.Path) is not { IsFolder: false } file)
            return null;
        if (known.Read is { } read && read.Modified == file.Modified)
            return read.Properties;
        DocumentProperties? properties = null;
        try
        {
            properties = Read(files, known.Path, null, null).Properties;
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or InvalidDataException or FormatException or PasswordException or SecurityException)
        {
            // Its name has to do.
        }
        known.Read = (file.Modified, properties);
        return properties;
    }

    /// <summary>The add-ins macros or the program added to the list (Application.AddIns), in the order of their names.</summary>
    internal List<KnownAddIn> AddInList { get; } = [];

    /// <summary>The workbook of an add-in, where it is open.</summary>
    internal Workbook? OpenAddIn(KnownAddIn known) => opened.Find(o => o.IsAddIn && string.Equals(o.Book.FileName, known.Path, StringComparison.OrdinalIgnoreCase))?.Book;

    /// <summary>All of them, with the open workbooks that are add-ins without having been added.</summary>
    internal IReadOnlyList<KnownAddIn> AddInsOpen => [.. AddInList, .. opened.Where(o => o.IsAddIn && o.Book.FileName is { } path && !AddInList.Exists(a => a.Path.Equals(path, StringComparison.OrdinalIgnoreCase))).Select(o => new KnownAddIn(o.Book.FileName!))];

    /// <summary>
    /// Adds an add-in to those macros and the user can choose: a workbook of functions and macros the host has the file of.
    /// </summary>
    /// <param name="path">The whole path of the file.</param>
    /// <exception cref="FileNotFoundException">The host has no such file.</exception>
    public void AddAddIn(string path)
    {
        ArgumentNullException.ThrowIfNull(path);
        if (FilesNeeded().Find(path) is not { IsFolder: false })
            throw new FileNotFoundException("There is no such add-in.", path);
        Know(path);
    }

    internal KnownAddIn Know(string path)
    {
        if (AddInList.Find(a => a.Path.Equals(path, StringComparison.OrdinalIgnoreCase)) is { } there)
            return there;
        var known = new KnownAddIn(path);
        AddInList.Add(known);
        AddInList.Sort((a, b) => StringComparer.OrdinalIgnoreCase.Compare(a.Path[(a.Path.LastIndexOfAny(['\\', '/']) + 1)..], b.Path[(b.Path.LastIndexOfAny(['\\', '/']) + 1)..]));
        return known;
    }

    /// <summary>
    /// Installs an add-in, or takes it out: its workbook is opened without a window, so that formulas of all others call its functions, or it is closed. Workbook_AddinInstall and Workbook_AddinUninstall are raised.
    /// </summary>
    /// <param name="path">The whole path of its file, which the application knows it by from then on.</param>
    /// <param name="installs">False takes it out.</param>
    public ValueTask InstallAddInAsync(string path, bool installs = true)
    {
        ArgumentNullException.ThrowIfNull(path);
        return InstallAsync(Know(path), installs);
    }

    internal async ValueTask InstallAsync(KnownAddIn known, bool installs)
    {
        var there = OpenAddIn(known);
        if (installs == (there != null))
            return;
        if (!installs)
        {
            await RaiseAsync(there!, "AddinUninstall", "WorkbookAddinUninstall");
            await CloseAsync(there!, false);
            return;
        }
        var front = active;
        var book = await OpenAsync(known.Path);
        if (!IsAddIn(book))
            await SetAddInAsync(book, true);
        book.Saved = true;
        if (front != null && active != front && opened.Exists(o => o.Book == front))
            await ActivateAsync(front);
        await RaiseAsync(book, "AddinInstall", "WorkbookAddinInstall");
    }
}
