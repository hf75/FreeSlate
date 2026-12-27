using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// The editor of macros (Application.VBE): the projects of the open workbooks. The windows it has in Office are not here; what macros do with them, hiding the editor while they work above all, does nothing.
/// </summary>
sealed class EditorObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<EditorObject>("VBE", t =>
    {
        t.Get("Version As String", _ => "7.01");
        t.Get("VBProjects As VBProjects", o => new ProjectsObject(o.Excel));
        t.Get("ActiveVBProject As VBProject", o => o.Front is { } book ? new ProjectObject(book) : VbaValue.Nothing);
        t.Set("ActiveVBProject As VBProject", (o, value) => o.Excel.ChosenProject = value.As<ProjectObject>()?.Book ?? throw ExcelErrors.Mismatch());
        // The module shown last, else the first of the project in front.
        t.Get("SelectedVBComponent As VBComponent", o => o.Shown is { } shown ? new ComponentObject(shown.Book, shown.Module) : o.Front is { } book ? new ComponentObject(book, o.Excel.ProjectFor(book).Modules[0]) : VbaValue.Nothing);
        t.Get("ActiveCodePane As CodePane", o => o.Shown is { } shown ? new CodePaneObject(shown.Book, shown.Module) : VbaValue.Nothing);
        t.Set("ActiveCodePane As CodePane", (o, value) => o.Excel.ShownModule = value.As<CodePaneObject>() is { } pane ? (pane.Book, pane.Module) : throw ExcelErrors.Mismatch());
        t.Get("CodePanes As CodePanes", o => new CodePanesObject(o.Excel));
        t.Get("Windows As Windows", o => new EditorWindowsObject(o.Excel));
        t.Get("MainWindow As Window", o => new EditorWindowObject(o.Excel, 12, null));
        t.Get("ActiveWindow As Window", o => o.Shown is { } shown ? new EditorWindowObject(o.Excel, 0, shown.Module) : VbaValue.Nothing);
        t.Get("CommandBars As CommandBars", o => new CommandBarsObject(o.Excel, ofEditor: true));
        t.Get("Events As Events", o => new EditorEventsObject(o.Excel));
        t.Get("Addins As Addins", o => new EditorAddInsObject(o.Excel));
        t.Harmless("Windows, MainWindow, ActiveWindow");
    });

    public override VbaType Type => Described;

    public override object Identity => (Excel, "VBE");

    Workbook? Front => Excel.ChosenProject is { } chosen && chosen.Application == Excel ? chosen : Excel.ActiveWorkbook;

    (Workbook Book, VbaModule Module)? Shown => Excel.ShownModule is { } shown && shown.Book.Application == Excel && shown.Book.Macros?.Modules.Contains(shown.Module) == true ? shown : null;
}

/// <summary>The windows of modules that are open (VBE.CodePanes): the one shown last.</summary>
sealed class CodePanesObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<CodePanesObject>("CodePanes", t =>
    {
        t.Get("Count As Long", o => o.All.Count);
        t.Get("Item(index) As CodePane", (o, a) => ArgumentReading.Place(a[0], o.All.Count) is >= 0 and var place ? o.All[place] : throw ExcelErrors.OutOfRange());
        t.Default("Item");
        t.Each(o => o.All);
        t.Get("Current As CodePane", o => o.All is [var one, ..] ? one : VbaValue.Nothing);
        t.Get("Parent As VBE", o => new EditorObject(o.Excel));
        t.Get("VBE As VBE", o => new EditorObject(o.Excel));
        t.Hide("Current");
    });

    public override VbaType Type => Described;

    IReadOnlyList<CodePaneObject> All => new EditorObject(Excel).Call("ActiveCodePane").As<CodePaneObject>() is { } pane ? [pane] : [];
}

/// <summary>The windows of the editor.</summary>
sealed class EditorWindowsObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<EditorWindowsObject>("Windows", t =>
    {
        t.Get("Count As Long", o => o.All.Count);
        t.Get("Item(index) As Window", (o, a) => ArgumentReading.Place(a[0], o.All.Count, i => o.All[i].Caption) is >= 0 and var place ? o.All[place] : throw ExcelErrors.OutOfRange());
        t.Default("Item");
        t.Each(o => o.All);
        t.Get("Parent As Object", o => new EditorObject(o.Excel));
        t.Get("VBE As VBE", o => new EditorObject(o.Excel));
        t.Refused("CreateToolWindow", "is for programs that extend the editor");
        t.Harmless("Count, Item");
    });

    public override VbaType Type => Described;

    /// <summary>The kinds of windows the editor has: the immediate window, the one of the projects, that of properties; and the one of the module shown last.</summary>
    IReadOnlyList<EditorWindowObject> All
    {
        get
        {
            var all = new List<EditorWindowObject>();
            foreach (var kind in new[] { 6, 7, 5 })
                all.Add(new(Excel, kind, null));
            if (Excel.ShownModule is { } shown)
                all.Add(new(Excel, 0, shown.Module));
            return all;
        }
    }
}

/// <summary>A window of the editor, which is nowhere to be seen: it keeps what it is told.</summary>
/// <param name="excel">The application.</param>
/// <param name="kind">Which it is (vbext_WindowType): 0 that of a module, 12 the main one.</param>
/// <param name="module">The module whose text it would show.</param>
sealed class EditorWindowObject(ExcelApplication excel, int kind, VbaModule? module) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<EditorWindowObject>("Window", t =>
    {
        t.Get("Caption As String", o => o.Caption);
        t.Get("Type As vbext_WindowType", o => o.Kind);
        t.Kept("Visible As Boolean", false);
        t.Kept("Left As Long", 0);
        t.Kept("Top As Long", 0);
        t.Kept("Width As Long", 800);
        t.Kept("Height As Long", 600);
        t.Kept("WindowState As vbext_WindowState", 0);
        t.Method("Close", o => o.Keep("Visible", false));
        t.Method("SetFocus", o => o.Keep("Visible", true));
        t.Get("Collection As Windows", o => new EditorWindowsObject(o.Excel));
        t.Get("VBE As VBE", o => new EditorObject(o.Excel));
        t.Get("LinkedWindowFrame As Window", _ => VbaValue.Nothing);
        t.Get("HWnd As Long", _ => 0);
        t.Hide("HWnd");
        t.Get("LinkedWindows As LinkedWindows", o => new LinkedWindowsObject(o));
        t.Harmless("Caption, Type, Close, SetFocus, LinkedWindowFrame, HWnd");
    });

    public int Kind => kind;

    public string Caption => kind switch { 0 or 1 => module?.Name ?? "", 5 => "Immediate", 6 => "Project", 7 => "Properties", _ => "Microsoft Visual Basic for Applications" };

    public override VbaType Type => Described;

    public override object KeptBy => (Type, kind, module);

    public override object Identity => (Excel, Type, kind, module);
}

/// <summary>The windows docked in another one (Window.LinkedWindows): there are none, whatever a macro wants to dock.</summary>
sealed class LinkedWindowsObject(EditorWindowObject window) : ApplicationPart(window.Excel)
{
    public static readonly VbaType Described = VbaType.Of<LinkedWindowsObject>("LinkedWindows", t =>
    {
        t.Get("Count As Long", _ => 0);
        t.Get("Item(index) As Window", (_, _) => throw ExcelErrors.OutOfRange());
        t.Default("Item");
        t.Each(_ => []);
        t.Method("Add(Window As Window)", (_, _) => { });
        t.Method("Remove(Window As Window)", (_, _) => { });
        t.Get("Parent As Window", o => o.Window);
        t.Get("VBE As VBE", o => new EditorObject(o.Excel));
        t.Hide("Parent");
        t.Harmless("Count, Item, Add, Remove");
    });

    EditorWindowObject Window => window;

    public override VbaType Type => Described;
}

/// <summary>The programs that extend the editor (VBE.Addins): none do here.</summary>
sealed class EditorAddInsObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<EditorAddInsObject>("Addins", t =>
    {
        t.Get("Count As Long", _ => 0);
        t.Get("Item(index) As AddIn", (_, _) => throw ExcelErrors.OutOfRange());
        t.Default("Item");
        t.Each(_ => []);
        t.Method("Update", _ => { });
        t.Get("Parent As Object", o => new EditorObject(o.Excel));
        t.Get("VBE As VBE", o => new EditorObject(o.Excel));
        t.Harmless("Count, Item, Update");
    });

    public override VbaType Type => Described;
}

/// <summary>The program the editor is one of, as its objects tell it: the version alone.</summary>
sealed class EditorProgramObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<EditorProgramObject>("Application", t => t.Get("Version As String", _ => "7.01"));

    public override VbaType Type => Described;
}

/// <summary>Where extensions of the editor get the objects whose events they listen to (VBE.Events).</summary>
sealed class EditorEventsObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<EditorEventsObject>("Events", t =>
    {
        // Without a project (Nothing) those of all.
        t.Get("ReferencesEvents(VBProject As VBProject) As ReferencesEvents", (o, a) => new ReferencesEventsObject(o.Excel, a[0].As<ProjectObject>()?.Book));
        t.Get("CommandBarEvents(CommandBarControl As Object) As CommandBarEvents", (o, a) => new CommandBarEventsObject(o.Excel, a[0].As<CommandBarControlObject>()?.Command ?? throw ExcelErrors.Mismatch()));
    });

    public override VbaType Type => Described;
}

/// <summary>Says when references of a project are added and removed.</summary>
/// <param name="excel">The application.</param>
/// <param name="book">The workbook with the project; null for all.</param>
sealed class ReferencesEventsObject(ExcelApplication excel, Workbook? book) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<ReferencesEventsObject>("ReferencesEvents", t => t.Raises("ItemAdded, ItemRemoved"));

    public override VbaType Type => Described;

    public override object Identity => (Excel, "ReferencesEvents", book);
}

/// <summary>Says when the user chooses a command of a bar or menu.</summary>
sealed class CommandBarEventsObject(ExcelApplication excel, ExcelCommand command) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<CommandBarEventsObject>("CommandBarEvents", t => t.Raises("Click"));

    public override VbaType Type => Described;

    public override object Identity => (Excel, "CommandBarEvents", command);
}
