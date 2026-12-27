using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

/// <summary>What a bar of commands is.</summary>
public enum ExcelCommandBarKind
{
    /// <summary>A bar of buttons.</summary>
    Toolbar,

    /// <summary>A bar of menus above the sheet.</summary>
    MenuBar,

    /// <summary>A menu: one that opens from a bar, or the context menu of something.</summary>
    Menu,
}

/// <summary>
/// A bar or a menu with commands of macros (Application.CommandBars). Programs of today have a ribbon instead, but macros still put their commands on bars, into the menus of old and into context menus:
/// a program finds them here, shows them where it likes and says which one the user chose (<see cref="ExcelApplication.ClickAsync(ExcelCommand)"/>).
/// </summary>
public sealed class ExcelCommandBar
{
    readonly List<ExcelCommand> commands = [];

    internal ExcelCommandBar(string name, ExcelCommandBarKind kind, bool isBuiltIn, int position)
    {
        (Name, Kind, IsBuiltIn, Position) = (name, kind, isBuiltIn, position);
        Protection = !isBuiltIn ? 0 : kind switch { ExcelCommandBarKind.MenuBar => 8, ExcelCommandBarKind.Menu => 22, _ => 0 };
    }

    /// <summary>The name: "Cell" for the context menu of cells, "Row", "Column", "Ply" for those of rows, columns and tabs, "Worksheet Menu Bar" for the menus of old.</summary>
    public string Name { get; internal set; }

    public ExcelCommandBarKind Kind { get; }

    /// <summary>Whether it is one of Excel's own.</summary>
    public bool IsBuiltIn { get; }

    /// <summary>Whether macros want it shown; menus never are by themselves.</summary>
    public bool IsVisible { get; internal set; }

    /// <summary>False where macros do not let the user use it.</summary>
    public bool IsEnabled { get; internal set; } = true;

    /// <summary>The commands in their order: those of macros, and of Excel's own the ones macros usually ask for.</summary>
    public IReadOnlyList<ExcelCommand> Commands => commands;

    /// <summary>The command that opens it; null for a bar and a context menu.</summary>
    public ExcelCommand? Owner { get; internal init; }

    /// <summary>Where it stands, by Excel's number: 0 left, 1 top, 2 right, 3 bottom, 4 floating, 5 a menu.</summary>
    public int Position { get; internal set; }

    internal int Protection { get; set; }

    /// <summary>Whether it was deleted: its members raise an error then (measured: 424).</summary>
    internal bool IsDeleted { get; set; }

    internal void Put(ExcelCommand command, int place)
    {
        command.Bar?.commands.Remove(command);
        command.Bar = this;
        commands.Insert(Math.Clamp(place, 0, commands.Count), command);
    }

    internal void Remove(ExcelCommand command)
    {
        commands.Remove(command);
        command.Bar = null;
    }

    public override string ToString() => Name;
}

/// <summary>What a command looks like.</summary>
public enum ExcelCommandKind
{
    Button = 1,

    /// <summary>A box for a text.</summary>
    Edit = 2,

    /// <summary>A list to choose from.</summary>
    DropDown = 3,

    /// <summary>A list to choose from, or a text beside it.</summary>
    ComboBox = 4,

    /// <summary>A menu that opens.</summary>
    Popup = 10,
}

/// <summary>A command on a bar or in a menu (CommandBarControl).</summary>
public sealed class ExcelCommand
{
    internal ExcelCommand(ExcelCommandKind kind, int id = 1, string caption = "")
    {
        (Kind, Id, Caption) = (kind, id, caption);
        if (kind == ExcelCommandKind.Popup)
            Menu = new ExcelCommandBar(caption, ExcelCommandBarKind.Menu, id != 1, 5) { Owner = this };
    }

    public ExcelCommandKind Kind { get; }

    /// <summary>1 for a command of a macro; else the number of the one of Excel's own (19 for Copy).</summary>
    public int Id { get; }

    /// <summary>What it is called, with "&amp;" before the letter that chooses it; "-" for a line between others, as macros of Excel 5 make it.</summary>
    public string Caption { get; internal set; }

    /// <summary>The help beside the pointer: the caption where macros gave no other.</summary>
    public string Tooltip => tooltip ?? Caption;

    internal string? tooltip;

    public string Description { get; internal set; } = "";

    /// <summary>The keys shown beside a button in a menu ("Ctrl+Q"), which do not choose it by themselves.</summary>
    public string Shortcut { get; internal set; } = "";

    public bool IsEnabled { get; internal set; } = true;

    public bool IsVisible { get; internal set; } = true;

    /// <summary>Whether a line stands before it.</summary>
    public bool BeginsGroup { get; internal set; }

    /// <summary>Whether a button is shown pressed.</summary>
    public bool IsDown => State == -1;

    /// <summary>The number of the picture on a button; 0 for none.</summary>
    public int FaceId { get; internal set; }

    /// <summary>Whether a button shows its caption, its picture, or both, by Excel's number (MsoButtonStyle: 0 as it is usual where it stands, 1 the picture, 2 the caption, 3 both).</summary>
    public int Style { get; internal set; }

    /// <summary>The menu a popup opens.</summary>
    public ExcelCommandBar? Menu { get; }

    /// <summary>What a list offers.</summary>
    public IReadOnlyList<string> Choices => choices;

    internal readonly List<string> choices = [];

    /// <summary>The text of a list or a box: what was chosen or typed last (<see cref="ExcelApplication.ChooseAsync"/>).</summary>
    public string Text { get; internal set; } = "";

    internal string Parameter { get; set; } = "";

    internal string Tag { get; set; } = "";

    internal int State { get; set; }

    /// <summary>The bar it is on; null once it was deleted.</summary>
    internal ExcelCommandBar? Bar { get; set; }

    internal bool IsBuiltIn => Id != 1;

    public override string ToString() => Caption.Replace("&", "", StringComparison.Ordinal);
}

public sealed partial class ExcelApplication
{
    List<ExcelCommandBar>? bars;

    /// <summary>The bars and menus macros put commands on, Excel's own among them; see <see cref="ExcelCommandBar"/>.</summary>
    public IReadOnlyList<ExcelCommandBar> CommandBars => [.. Bars.Where(b => b.Name.Length > 0)];

    /// <summary>All of them as macros count them: between those that are known here lie others of Excel's, which have no name and no commands, so that each has the number it has in Excel.</summary>
    internal List<ExcelCommandBar> Bars => bars ??= ExcelBars.Make(Culture.Language.Name == "de");

    List<ExcelCommandBar>? editorBars;

    /// <summary>The bars and menus of the editor of macros (VBE.CommandBars), which extensions of it put commands on; Excel's own have no commands here.</summary>
    public IReadOnlyList<ExcelCommandBar> EditorCommandBars => EditorBars;

    internal List<ExcelCommandBar> EditorBars => editorBars ??= ExcelBars.MakeEditor(Culture.Language.Name == "de");

    /// <summary>The bars a bar is one of.</summary>
    internal List<ExcelCommandBar> BarsWith(ExcelCommandBar bar) => editorBars?.Contains(bar) == true ? editorBars : Bars;

    /// <summary>The bars of menus Excel 5 had beside those of worksheets and charts, which are empty (MenuBars).</summary>
    internal IReadOnlyList<ExcelCommandBar> OldBars { get; } = [.. Enumerable.Range(0, 7).Select(_ => new ExcelCommandBar("", ExcelCommandBarKind.MenuBar, true, 1))];

    /// <summary>The menu bars macro sheets made, by the numbers ADD.BAR gave them.</summary>
    internal SortedDictionary<int, ExcelCommandBar> NumberedBars { get; } = [];

    /// <summary>The command whose macro runs (CommandBars.ActionControl).</summary>
    internal ExcelCommand? Clicked { get; private set; }

    /// <summary>
    /// The user chose a command of macros: the listeners for its click are called, then the macro it is assigned (OnAction). One of Excel's own is the program's to do (<see cref="IExcelHost.DoCommand"/>).
    /// </summary>
    public async ValueTask ClickAsync(ExcelCommand command)
    {
        ArgumentNullException.ThrowIfNull(command);
        var before = Clicked;
        Clicked = command;
        try
        {
            var target = CommandBarControlObject.Of(this, command);
            if (command.Kind == ExcelCommandKind.Button)
            {
                var refused = new VbaValue[] { target, false };
                await RaiseAsync(target, "Click", refused);
                // Extensions of the editor hear of it by an object of its own (VBE.Events.CommandBarEvents).
                var heard = new VbaValue[] { target, refused[1], false };
                await RaiseAsync(new CommandBarEventsObject(this, command), "Click", heard);
                if ((heard[1].ToBoolean() || heard[2].ToBoolean()) && command.IsBuiltIn)
                    return;
            }
            else if (command.Kind is ExcelCommandKind.ComboBox or ExcelCommandKind.DropDown)
            {
                await RaiseAsync(target, "Change", target);
            }
            if (assigned.TryGetValue((command, "OnAction"), out var there))
                await RunNamedAsync(there.Macro, there.From);
            else if (command.IsBuiltIn)
                await Host.DoCommand(this, ExcelBars.NameOf(command.Id));
        }
        finally
        {
            Clicked = before;
        }
    }

    /// <summary>A macro chooses a command (Execute). One whose macro is not there does nothing: Excel tells the user, and goes on (measured).</summary>
    internal async ValueTask ExecuteAsync(ExcelCommand command)
    {
        if (!assigned.TryGetValue((command, "OnAction"), out var there) || IsThere(there.Macro, there.From))
            await ClickAsync(command);
    }

    /// <summary>Whether a macro a text names can be run.</summary>
    bool IsThere(string macro, Workbook? from)
    {
        try
        {
            var (book, procedure, _) = CallOf(macro, from);
            return Find(book).AllowsMacros && Machine(book)?.HasProcedure(procedure) == true;
        }
        catch (VbaException)
        {
            return false;
        }
    }

    /// <summary>Gives a copy of something the macro of the first one.</summary>
    internal void CopyMacroFor(object from, object to, string name)
    {
        if (assigned.TryGetValue((from, name), out var there))
            assigned[(to, name)] = there;
    }

    /// <summary>The picture CopyFace took from a button.</summary>
    internal int CopiedFace { get; set; }

    /// <summary>The user chose from a list on a bar, or typed a text into its box: the macro it is assigned runs and reads it.</summary>
    /// <exception cref="ArgumentException">The list does not offer the text, and none may be typed.</exception>
    public ValueTask ChooseAsync(ExcelCommand command, string text)
    {
        ArgumentNullException.ThrowIfNull(command);
        ArgumentNullException.ThrowIfNull(text);
        if (command.Kind is ExcelCommandKind.Button or ExcelCommandKind.Popup || command.Kind == ExcelCommandKind.DropDown && !command.Choices.Contains(text))
            throw new ArgumentException($"\"{command}\" does not offer \"{text}\".", nameof(text));
        command.Text = text;
        return ClickAsync(command);
    }
}

/// <summary>Excel's own bars and menus, as far as macros ask for them: their names and places were measured; of their commands there are those macros of old search, enable and disable.</summary>
static class ExcelBars
{
    // The place of a bar among all, its name, its position (4: floating).
    static readonly (int Index, string Name, int Position)[] Toolbars =
    [
        (3, "PivotTable Field List", 2), (4, "WordArt", 4), (5, "Picture", 4), (10, "Standard", 1), (11, "Formatting", 1), (12, "PivotTable", 4), (13, "Chart", 4), (14, "Reviewing", 1), (15, "Forms", 4), (16, "Stop Recording", 4),
        (17, "External Data", 4), (18, "Formula Auditing", 4), (19, "Full Screen", 4), (20, "Circular Reference", 4), (22, "Visual Basic", 4), (23, "Web", 1), (24, "Control Toolbox", 4), (25, "Exit Design Mode", 4), (26, "Refresh", 4),
        (27, "Watch Window", 4), (32, "Borders", 4), (33, "Protection", 4), (34, "Text To Speech", 4), (35, "List", 4), (36, "Compare Side by Side", 4), (85, "Drawing", 3), (141, "Task Pane", 2),
    ];

    static readonly (int Index, string Name)[] Menus =
    [
        (37, "Workbook tabs"), (38, "Cell"), (39, "Column"), (40, "Row"), (44, "Ply"), (45, "XLM Cell"), (46, "Document"), (47, "Desktop"), (48, "Nondefault Drag and Drop"), (49, "AutoFill"),
        (50, "Button"), (51, "Dialog"), (52, "Series"), (53, "Plot Area"), (54, "Floor and Walls"), (55, "Trendline"), (60, "Formula Bar"), (61, "PivotTable Context Menu"), (62, "Query"), (63, "Query Layout"), (64, "AutoCalculate"),
        (65, "Object/Plot"), (66, "Title Bar (Charting)"), (67, "Layout"), (68, "Pivot Chart Popup"), (69, "Phonetic Information"), (74, "List Range Popup"), (75, "List Range Layout Popup"), (76, "XML Range Popup"), (114, "Shapes"),
        (115, "Inactive Chart"), (116, "Excel Control"), (117, "Curve"), (118, "Curve Node"), (119, "Curve Segment"), (120, "Pictures Context Menu"), (121, "OLE Object"), (122, "ActiveX Control"), (123, "WordArt Context Menu"), (124, "Rotate Mode"),
        (125, "Connector"), (203, "Built-in Menus"),
    ];

    /// <summary>How many Excel has.</summary>
    const int Count = 203;

    // The commands of Excel's own macros name by their numbers: the number, the name programs with a ribbon have for it, the caption in English and in German.
    static readonly (int Id, string Name, string English, string German)[] Known =
    [
        (30002, "File", "&File", "&Datei"), (30003, "Edit", "&Edit", "&Bearbeiten"), (30004, "View", "&View", "&Ansicht"), (30005, "Insert", "&Insert", "&Einfügen"), (30006, "Format", "F&ormat", "Forma&t"),
        (30007, "Tools", "&Tools", "E&xtras"), (30011, "Data", "&Data", "Date&n"), (30009, "Window", "&Window", "&Fenster"), (30010, "Help", "&Help", "&?"),
        (30017, "Macro", "&Macro", "&Makro"), (30165, "Debug", "&Debug", "&Testen"), (30012, "Run", "&Run", "A&usführen"), (30038, "AddIns", "&Add-Ins", "&Add-Ins"),
        (2520, "FileNewDefault", "&New", "&Neu"), (23, "FileOpen", "&Open...", "Ö&ffnen..."), (3, "FileSave", "&Save", "&Speichern"), (748, "FileSaveAs", "Save &As...", "Speichern &unter..."), (106, "FileClose", "&Close", "S&chließen"),
        (4, "FilePrint", "&Print...", "&Drucken..."), (109, "FilePrintPreview", "Print Pre&view", "Seiten&ansicht"), (752, "FileExit", "E&xit", "&Beenden"), (2, "Spelling", "&Spelling...", "&Rechtschreibung..."),
        (21, "Cut", "Cu&t", "&Ausschneiden"), (19, "Copy", "&Copy", "&Kopieren"), (22, "Paste", "&Paste", "E&infügen"), (755, "PasteSpecialDialog", "Paste &Special...", "I&nhalte einfügen..."), (108, "FormatPainter", "&Format Painter", "Format ü&bertragen"),
        (128, "Undo", "&Undo", "&Rückgängig"), (129, "Redo", "&Redo", "&Wiederholen"), (113, "Bold", "&Bold", "&Fett"), (114, "Italic", "&Italic", "&Kursiv"), (115, "Underline", "&Underline", "&Unterstrichen"),
        (120, "AlignLeft", "&Align Left", "&Linksbündig"), (122, "AlignCenter", "&Center", "&Zentriert"), (121, "AlignRight", "Align &Right", "&Rechtsbündig"),
        (3181, "InsertCellstMenu", "&Insert...", "&Zellen einfügen..."), (292, "CellsDelete", "&Delete...", "Zellen &löschen..."), (3125, "ClearContents", "Clear Co&ntents", "Inhalte l&öschen"), (2031, "ReviewNewComment", "Insert Co&mment", "Ko&mmentar einfügen"),
        (855, "FormatCellsDialog", "&Format Cells...", "Zellen &formatieren..."), (1576, "HyperlinkInsert", "&Hyperlink...", "&Hyperlink..."), (847, "SheetDelete", "&Delete", "&Löschen"), (889, "SheetRename", "&Rename", "&Umbenennen"),
        (210, "SortAscendingExcel", "Sort &Ascending", "&Aufsteigend sortieren"), (211, "SortDescendingExcel", "Sort Des&cending", "A&bsteigend sortieren"), (226, "AutoSum", "&AutoSum", "Auto&Summe"), (186, "MacroPlay", "&Macros...", "&Makros..."),
    ];

    /// <summary>The commands of some of them.</summary>
    static readonly (string Bar, int[] Commands)[] Contents =
    [
        ("Worksheet Menu Bar", [30002, 30003, 30004, 30005, 30006, 30007, 30011, 30009, 30010]), ("Standard", [2520, 23, 3, 4, 109, 2, 21, 19, 22, 108, 128, 129, 1576, 226, 210, 211]),
        ("Formatting", [113, 114, 115, 120, 122, 121]), ("Cell", [21, 19, 22, 755, 3181, 292, 3125, 2031, 855, 1576]), ("Row", [21, 19, 22, 755, 3181, 292, 3125, 855]), ("Column", [21, 19, 22, 755, 3181, 292, 3125, 855]),
        ("Ply", [847, 889]),
    ];

    /// <summary>The commands of the menus of old.</summary>
    static readonly (int Menu, int[] Commands)[] MenuContents =
        [(30002, [2520, 23, 106, 3, 748, 109, 4, 752]), (30003, [128, 129, 21, 19, 22, 755, 292]), (30005, [2031, 1576]), (30006, [855]), (30007, [2, 30017]), (30017, [186]), (30011, [210, 211])];

    /// <summary>The bars and menus of a new application.</summary>
    /// <param name="inGerman">Whether its commands have German captions.</param>
    public static List<ExcelCommandBar> Make(bool inGerman)
    {
        var bars = new SortedList<int, ExcelCommandBar>
        {
            [1] = new("Worksheet Menu Bar", ExcelCommandBarKind.MenuBar, true, 1) { IsVisible = true }, [2] = new("Chart Menu Bar", ExcelCommandBarKind.MenuBar, true, 1),
        };
        foreach (var (index, name, position) in Toolbars)
            bars[index] = new ExcelCommandBar(name, ExcelCommandBarKind.Toolbar, true, position) { IsVisible = name is "Standard" or "Formatting", IsEnabled = name is not ("PivotTable Field List" or "Task Pane"), Protection = name switch { "PivotTable Field List" => 65, "Task Pane" or "Watch Window" => 1, _ => 0 } };
        foreach (var (index, name) in Menus)
            bars[index] = new ExcelCommandBar(name, ExcelCommandBarKind.Menu, true, 5);
        for (var index = 1; index <= Count; index++)
            bars.TryAdd(index, new ExcelCommandBar("", ExcelCommandBarKind.Menu, true, 5));
        foreach (var bar in bars.Values)
            Fill(bar, inGerman);
        return [.. bars.Values];
    }

    /// <summary>The bars and menus of the editor of macros, as its documentation names them.</summary>
    public static List<ExcelCommandBar> MakeEditor(bool inGerman)
    {
        var menus = new ExcelCommandBar("Menu Bar", ExcelCommandBarKind.MenuBar, true, 1) { IsVisible = true };
        foreach (var id in new[] { 30002, 30003, 30004, 30005, 30006, 30165, 30012, 30007, 30038, 30009, 30010 })
        {
            var known = Array.Find(Known, k => k.Id == id);
            menus.Put(new ExcelCommand(ExcelCommandKind.Popup, id, inGerman ? known.German : known.English) { FaceId = id }, menus.Commands.Count);
        }
        var all = new List<ExcelCommandBar> { menus };
        foreach (var name in new[] { "Standard", "Edit", "Debug", "UserForm" })
            all.Add(new ExcelCommandBar(name, ExcelCommandBarKind.Toolbar, true, name == "Standard" ? 1 : 4) { IsVisible = name == "Standard" });
        foreach (var name in new[] { "Code Window", "Code Window (Break)", "Project Window", "Project Window (Break)", "Immediate Window", "Watch Window", "Locals Window", "Object Browser", "MSForms", "MSForms Control", "MSForms Control Group" })
            all.Add(new ExcelCommandBar(name, ExcelCommandBarKind.Menu, true, 5));
        return all;
    }

    /// <summary>Puts its own commands on a bar, in the place of all others.</summary>
    public static void Fill(ExcelCommandBar bar, bool inGerman)
    {
        foreach (var command in bar.Commands.ToArray())
            bar.Remove(command);
        foreach (var id in Contents.FirstOrDefault(c => c.Bar == bar.Name).Commands ?? [])
            bar.Put(MakeCommand(id, inGerman), bar.Commands.Count);
    }

    /// <summary>One of the commands by its number; without a caption where the number is not known here.</summary>
    public static ExcelCommand MakeCommand(int id, bool inGerman)
    {
        var known = Array.Find(Known, k => k.Id == id);
        var command = new ExcelCommand(id is >= 30000 and < 31000 ? ExcelCommandKind.Popup : ExcelCommandKind.Button, id, known.Name == null ? "" : inGerman ? known.German : known.English) { FaceId = id };
        foreach (var inside in Array.Find(MenuContents, m => m.Menu == id).Commands ?? [])
            command.Menu!.Put(MakeCommand(inside, inGerman), command.Menu.Commands.Count);
        return command;
    }

    /// <summary>The numbers of all commands known here and what is written on them in English and German.</summary>
    public static IEnumerable<(int Id, string English, string German)> Captions => Known.Select(k => (k.Id, k.English, k.German));

    /// <summary>The name programs with a ribbon have for one of Excel's own commands ("Copy"); its number for others.</summary>
    public static string NameOf(int id) => Array.Find(Known, k => k.Id == id).Name ?? id.ToString(System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>The caption of a command by that name; null for one that is not known here.</summary>
    public static string? CaptionOf(string name, bool inGerman) => Array.Find(Known, k => k.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) is { Name: not null } known ? (inGerman ? known.German : known.English).Replace("&", "", StringComparison.Ordinal) : null;
}
