using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

// The menus and toolbars of Excel 5 and 95, whose objects are hidden since: MenuBars, Menus, MenuItems, Toolbars, ToolbarButtons. Macros of that time still run; what they put there lies on the command bars that took their place.

/// <summary>What all of them have alike: a bar or a command, and the reason for its errors.</summary>
abstract class OldMenuPart(ExcelApplication excel) : ApplicationPart(excel)
{
    protected static VbaException Failed(string member, string type) => ExcelErrors.CannotGet(member, type);

    protected bool InGerman => Excel.Culture.Language.Name == "de";

    internal void Tell() => Excel.Host.SettingChanged(Excel, "CommandBars");

    /// <summary>The place among commands an argument means: a number or a caption; behind all where it is left out.</summary>
    internal static int PlaceOf(VbaArguments a, int index, IReadOnlyList<ExcelCommand> among)
    {
        if (!a.Has(index))
            return among.Count;
        return Of(a[index], among) is >= 0 and var place ? place : among.Count;
    }

    internal static int Of(VbaValue index, IReadOnlyList<ExcelCommand> among) =>
        ArgumentReading.Place(index, among.Count, i => among[i].Caption) is >= 0 and var place ? place : ArgumentReading.Place(index, among.Count, i => among[i].ToString());
}

/// <summary>MenuBars: the bar of menus of a worksheet, of a chart, and seven more of Excel's own (measured: 9), which are empty here.</summary>
sealed class MenuBarsObject(ExcelApplication excel) : OldMenuPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<MenuBarsObject>("MenuBars", t =>
    {
        t.Collection("MenuBar", o => o.All.Count, (o, index) => o.Find(index));
        t.Method("Add([Name]) As MenuBar", (o, a) =>
        {
            var name = a.Text(0, "")!;
            if (name.Length > 0 && o.All.Exists(b => b.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
                throw ExcelErrors.MethodFailed("Add", "MenuBars");
            var bar = new ExcelCommandBar(name.Length > 0 ? name : "MenuBar" + (o.All.Count - 8), ExcelCommandBarKind.MenuBar, false, 1);
            o.Excel.Bars.Add(bar);
            return new MenuBarObject(o.Excel, bar);
        });
        t.Inherits(Shared);
    });

    const int xlWorksheet = -4167, xlChart = -4109;

    List<ExcelCommandBar> All => [.. Excel.OldBars, .. Excel.Bars.Where(b => b.Kind == ExcelCommandBarKind.MenuBar)];

    VbaValue Find(VbaValue index)
    {
        var all = All;
        if (!index.IsText && index.ToInt32() is xlWorksheet or xlChart)
            return new MenuBarObject(Excel, Excel.Bars[index.ToInt32() == xlWorksheet ? 0 : 1]);
        if (!index.IsText && index.ToInt32() < 0)
            return new MenuBarObject(Excel, all[0]);
        return ArgumentReading.Place(index, all.Count, i => new MenuBarObject(Excel, all[i]).Caption) is >= 0 and var place ? new MenuBarObject(Excel, all[place]) : throw Failed("Item", "MenuBars");
    }

    public override VbaType Type => Described;
}

sealed class MenuBarObject(ExcelApplication excel, ExcelCommandBar bar) : OldMenuPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<MenuBarObject>("MenuBar", t =>
    {
        t.Method("Activate", o =>
        {
            foreach (var other in o.Excel.Bars.Where(b => b.Kind == ExcelCommandBarKind.MenuBar))
                other.IsVisible = other == o.Bar;
            o.Tell();
        });
        t.Get("BuiltIn As Boolean", o => o.Bar.IsBuiltIn);
        t.Property("Caption As String", o => o.Caption, (o, value) => o.Bar.Name = o.Bar.IsBuiltIn ? throw ExcelErrors.CannotSet("Caption", "MenuBar") : value.ToText());
        t.Get("Index As Long", o => o.Bar == o.Excel.Bars[0] ? -4167 : o.Bar == o.Excel.Bars[1] ? -4109 : o.Excel.OldBars.Count + o.Excel.Bars.Where(b => b.Kind == ExcelCommandBarKind.MenuBar).ToList().IndexOf(o.Bar) + 1);
        t.Get("Menus As Menus", o => new MenusObject(o.Excel, o.Bar));
        t.Method("Delete", o =>
        {
            var bar = o.Bar;
            if (bar.IsBuiltIn)
                throw ExcelErrors.MethodFailed("Delete", "MenuBar");
            if (bar.IsVisible)
                o.Excel.Bars[0].IsVisible = true;
            bar.IsDeleted = true;
            o.Excel.Bars.Remove(bar);
            o.Tell();
        });
        t.Method("Reset", o =>
        {
            if (o.Bar.IsBuiltIn)
                ExcelBars.Fill(o.Bar, o.InGerman);
            o.Tell();
        });
        t.Inherits(Shared);
    });

    ExcelCommandBar Bar => bar;

    /// <summary>"Worksheet" for the one that is called "Worksheet Menu Bar" among the command bars (measured).</summary>
    public string Caption => bar.IsBuiltIn ? bar.Name.Replace(" Menu Bar", "", StringComparison.Ordinal) : bar.Name;

    public override VbaType Type => Described;

    public override object Identity => (bar, "MenuBar");
}

sealed class MenusObject(ExcelApplication excel, ExcelCommandBar bar) : OldMenuPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<MenusObject>("Menus", t =>
    {
        t.Collection("Menu", o => o.Bar.Commands.Count, (o, index) => Of(index, o.Bar.Commands) is >= 0 and var place ? new MenuObject(o.Excel, o.Bar.Commands[place], null) : throw Failed("Item", "Menus"));
        t.Method("Add(Caption As String, [Before], [Restore]) As Menu", (o, a) =>
        {
            var command = new ExcelCommand(ExcelCommandKind.Popup, caption: a[0].ToText());
            o.Bar.Put(command, PlaceOf(a, 1, o.Bar.Commands));
            o.Tell();
            return new MenuObject(o.Excel, command, null);
        });
        t.Inherits(Shared);
    });

    ExcelCommandBar Bar => bar;

    public override VbaType Type => Described;

    public override VbaObject? Parent => new MenuBarObject(Excel, bar);
}

/// <summary>Menu: one of a bar, one within another, or a context menu (ShortcutMenus), which has no command it opens from.</summary>
sealed class MenuObject(ExcelApplication excel, ExcelCommand? command, ExcelCommandBar? shortcut) : OldMenuPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<MenuObject>("Menu", t =>
    {
        // A context menu has no caption but "-" (measured).
        t.Property("Caption As String", o => o.Command?.Caption ?? "-", (o, value) =>
        {
            (o.Command ?? throw ExcelErrors.CannotSet("Caption", "Menu")).Caption = value.ToText();
            o.Tell();
        });
        t.Property("Enabled As Boolean", o => o.Command?.IsEnabled ?? o.Content.IsEnabled, (o, value) =>
        {
            if (o.Command is { } command)
                command.IsEnabled = value;
            else
                o.Content.IsEnabled = value;
            o.Tell();
        });
        t.Get("Index As Long", o => o.Command is { Bar: { } bar } command ? bar.Commands.ToList().IndexOf(command) + 1 : 1);
        t.Get("MenuItems As MenuItems", o => new MenuItemsObject(o.Excel, o));
        t.Method("Delete", o =>
        {
            if (o.Command is not { } command)
                throw ExcelErrors.MethodFailed("Delete", "Menu");
            command.Bar!.Remove(command);
            o.Tell();
        });
        t.Inherits(Shared);
    });

    ExcelCommand? Command => command is { Bar: null } ? throw ExcelErrors.Deleted() : command;

    public ExcelCommandBar Content => command?.Menu ?? shortcut ?? throw ExcelErrors.Failed();

    /// <summary>A context menu by the number Excel 5 had for it (ShortcutMenus): that of cells is 3. Those that are no more are empty.</summary>
    public static MenuObject Shortcut(ExcelApplication excel, int number)
    {
        var name = number switch { 3 => "Cell", 4 => "Column", 5 => "Row", 6 => "Ply", 7 => "XLM Cell", 9 => "Desktop", 15 => "Button", 17 => "Series", 19 => "Plot Area", _ => "" };
        return new MenuObject(excel, null, excel.Bars.Find(b => name.Length > 0 && b.Name == name) ?? new ExcelCommandBar("", ExcelCommandBarKind.Menu, true, 5));
    }

    public override VbaType Type => Described;

    public override object Identity => ((object?)command ?? shortcut!, "Menu");

    public override VbaObject? Parent => command?.Bar is { Kind: ExcelCommandBarKind.MenuBar } bar ? new MenuBarObject(Excel, bar) : command?.Bar?.Owner is { } owner ? new MenuObject(Excel, owner, null) : Excel.Object;
}

sealed class MenuItemsObject(ExcelApplication excel, MenuObject menu) : OldMenuPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<MenuItemsObject>("MenuItems", t =>
    {
        t.Collection("Object", o => o.Bar.Commands.Count, (o, index) => Of(index, o.Bar.Commands) is >= 0 and var place ? o.Item(o.Bar.Commands[place]) : throw Failed("Item", "MenuItems"));
        t.Method("Add(Caption As String, [OnAction], [ShortcutKey], [Before], [Restore], [StatusBar], [HelpFile], [HelpContextID]) As MenuItem", (o, a) =>
        {
            // "-" is a line between the items.
            var command = new ExcelCommand(ExcelCommandKind.Button, caption: a[0].ToText());
            if (a.Text(1) is { } macro)
                o.Excel.SetMacroFor(command, "OnAction", macro, o.Excel.BookOf(a.Caller));
            o.Bar.Put(command, PlaceOf(a, 3, o.Bar.Commands));
            var item = new MenuItemObject(o.Excel, command);
            if (a.Text(5) is { } text)
                command.Description = text;
            if (a.Text(6) is { } file)
                item.Keep("HelpFile", file);
            if (a.Has(7))
                item.Keep("HelpContextID", a[7].ToInt32());
            o.Tell();
            return item;
        });
        t.Method("AddMenu(Caption As String, [Before], [Restore]) As Menu", (o, a) =>
        {
            var command = new ExcelCommand(ExcelCommandKind.Popup, caption: a[0].ToText());
            o.Bar.Put(command, PlaceOf(a, 1, o.Bar.Commands));
            o.Tell();
            return new MenuObject(o.Excel, command, null);
        });
        t.Inherits(Shared);
    });

    ExcelCommandBar Bar => menu.Content;

    VbaValue Item(ExcelCommand command) => command.Menu != null ? new MenuObject(Excel, command, null) : new MenuItemObject(Excel, command);

    public override VbaType Type => Described;

    public override VbaObject? Parent => menu;
}

sealed class MenuItemObject(ExcelApplication excel, ExcelCommand command) : OldMenuPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<MenuItemObject>("MenuItem", t =>
    {
        t.Property("Caption As String", o => o.Command.Caption, (o, value) => o.Change(c => c.Caption = value.ToText()));
        t.Property("Checked As Boolean", o => o.Command.State == -1, (o, value) => o.Change(c => c.State = value ? -1 : 0));
        t.Property("Enabled As Boolean", o => o.Command.IsEnabled, (o, value) => o.Change(c => c.IsEnabled = value));
        t.Property("OnAction As String", (o, _) => o.Excel.MacroFor(o.Command, "OnAction"), (o, a, value) => o.Excel.SetMacroFor(o.Command, "OnAction", value.ToText(), o.Excel.BookOf(a.Caller)));
        t.Property("StatusBar As String", o => o.Command.Description, (o, value) => o.Change(c => c.Description = value.ToText()));
        t.Kept("HelpContextID As Long", 0);
        t.Kept("HelpFile As String", "");
        t.Get("Index As Long", o => o.Command.Bar!.Commands.ToList().IndexOf(o.Command) + 1);
        t.Method("Delete", o =>
        {
            o.Command.Bar!.Remove(o.Command);
            o.Tell();
        });
        t.Inherits(Shared);
    });

    ExcelCommand Command => command.Bar == null ? throw ExcelErrors.Deleted() : command;

    void Change(Action<ExcelCommand> change)
    {
        change(Command);
        Tell();
    }

    public override VbaType Type => Described;

    public override object Identity => (command, "MenuItem");

    public override object KeptBy => command;

    public override VbaObject? Parent => Command.Bar!.Owner is { } owner ? new MenuObject(Excel, owner, null) : new MenuObject(Excel, null, Command.Bar);
}

/// <summary>Toolbars: the command bars with buttons, the standard one first (measured).</summary>
sealed class ToolbarsObject(ExcelApplication excel) : OldMenuPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<ToolbarsObject>("Toolbars", t =>
    {
        t.Collection("Toolbar", o => o.All.Count, (o, index) => ArgumentReading.Place(index, o.All.Count, i => o.All[i].Name) is >= 0 and var place ? new ToolbarObject(o.Excel, o.All[place]) : throw Failed("Item", "Toolbars"));
        t.Method("Add([Name]) As Toolbar", (o, a) =>
        {
            var name = a.Text(0, "Toolbar " + (o.All.Count(b => !b.IsBuiltIn) + 1))!;
            if (o.Excel.Bars.Exists(b => b.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
                throw ExcelErrors.MethodFailed("Add", "Toolbars");
            var bar = new ExcelCommandBar(name, ExcelCommandBarKind.Toolbar, false, 4);
            o.Excel.Bars.Add(bar);
            return new ToolbarObject(o.Excel, bar);
        });
        t.Inherits(Shared);
    });

    List<ExcelCommandBar> All => [.. Excel.Bars.Where(b => b.Kind == ExcelCommandBarKind.Toolbar).OrderBy(b => b.Name != "Standard")];

    public override VbaType Type => Described;
}

sealed class ToolbarObject(ExcelApplication excel, ExcelCommandBar bar) : OldMenuPart(excel)
{
    // Constants of old for where a bar stands, by those of the command bars: left, top, right, bottom, floating.
    static readonly int[] places = [-4131, -4160, -4152, -4107, 5];

    public static readonly VbaType Described = VbaType.Of<ToolbarObject>("Toolbar", t =>
    {
        t.Get("BuiltIn As Boolean", o => o.Bar.IsBuiltIn);
        t.Get("Name As String", o => o.Bar.Name);
        t.Property("Visible As Boolean", o => o.Bar.IsVisible, (o, value) =>
        {
            o.Bar.IsVisible = value;
            o.Tell();
        });
        t.Property("Position As Long", o => places[Math.Clamp(o.Bar.Position, 0, 4)], (o, value) => o.Bar.Position = Array.IndexOf(places, value.ToInt32()) is >= 0 and var place ? place : throw ExcelErrors.CannotSet("Position", "Toolbar"));
        t.Kept("Protection As XlToolbarProtection", -4143);
        t.Kept("Height, Left, Top, Width", "Long", 0);
        t.Get("ToolbarButtons As ToolbarButtons", o => new ToolbarButtonsObject(o.Excel, o.Bar));
        t.Method("Delete", o =>
        {
            var bar = o.Bar;
            if (bar.IsBuiltIn)
                throw ExcelErrors.MethodFailed("Delete", "Toolbar");
            bar.IsDeleted = true;
            o.Excel.Bars.Remove(bar);
            o.Tell();
        });
        t.Method("Reset", o =>
        {
            if (o.Bar.IsBuiltIn)
                ExcelBars.Fill(o.Bar, o.InGerman);
            o.Tell();
        });
        t.Inherits(Shared);
    });

    public ExcelCommandBar Bar => bar.IsDeleted ? throw ExcelErrors.Deleted() : bar;

    public override VbaType Type => Described;

    public override object Identity => (bar, "Toolbar");

    public override object KeptBy => (bar, "Toolbar");
}

sealed class ToolbarButtonsObject(ExcelApplication excel, ExcelCommandBar bar) : OldMenuPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<ToolbarButtonsObject>("ToolbarButtons", t =>
    {
        t.Collection("ToolbarButton", o => o.Bar.Commands.Count, (o, index) => Of(index, o.Bar.Commands) is >= 0 and var place ? new ToolbarButtonObject(o.Excel, o.Bar.Commands[place]) : throw Failed("Item", "ToolbarButtons"), index: "Index As Long");
        t.Method("Add([Button], [Before], [OnAction], [Pushed], [Enabled], [StatusBar], [HelpFile], [HelpContextID]) As ToolbarButton", (o, a) =>
        {
            // Without a number, or with 0, it is a gap between buttons.
            var command = new ExcelCommand(ExcelCommandKind.Button, caption: a.Whole(0, 0) == 0 ? "-" : "") { FaceId = a.Whole(0, 0), State = a.Flag(3, false) ? -1 : 0, IsEnabled = a.Flag(4, true), Description = a.Text(5, "")! };
            if (a.Text(2) is { } macro)
                o.Excel.SetMacroFor(command, "OnAction", macro, o.Excel.BookOf(a.Caller));
            o.Bar.Put(command, PlaceOf(a, 1, o.Bar.Commands));
            o.Tell();
            return new ToolbarButtonObject(o.Excel, command);
        });
        t.Inherits(Shared);
    });

    ExcelCommandBar Bar => bar;

    public override VbaType Type => Described;

    public override VbaObject? Parent => new ToolbarObject(Excel, bar);
}

sealed class ToolbarButtonObject(ExcelApplication excel, ExcelCommand command) : OldMenuPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<ToolbarButtonObject>("ToolbarButton", t =>
    {
        t.Get("BuiltIn As Boolean", o => o.Command.IsBuiltIn);
        t.Kept("BuiltInFace As Boolean", true);
        t.Get("ID As Long", o => o.Command.IsBuiltIn ? o.Command.Id : o.Command.FaceId);
        t.Get("IsGap As Boolean", o => o.Command.Caption == "-");
        t.Property("Name As String", o => o.Command.ToString(), (o, value) => o.Change(c => c.Caption = value.ToText()));
        t.Property("Enabled As Boolean", o => o.Command.IsEnabled, (o, value) => o.Change(c => c.IsEnabled = value));
        t.Property("Pushed As Boolean", o => o.Command.State == -1, (o, value) => o.Change(c => c.State = value ? -1 : 0));
        t.Property("OnAction As String", (o, _) => o.Excel.MacroFor(o.Command, "OnAction"), (o, a, value) => o.Excel.SetMacroFor(o.Command, "OnAction", value.ToText(), o.Excel.BookOf(a.Caller)));
        t.Property("StatusBar As String", o => o.Command.Description, (o, value) => o.Change(c => c.Description = value.ToText()));
        t.Kept("HelpContextID As Long", 0);
        t.Kept("HelpFile As String", "");
        t.Kept("Width As Long", 23);
        t.Method("CopyFace", o => o.Excel.CopiedFace = o.Command.FaceId);
        t.Method("PasteFace", o => o.Change(c => c.FaceId = o.Excel.CopiedFace));
        t.Method("Edit", _ => { });
        t.Harmless("Edit");
        t.Method("Reset", _ => { });
        t.Method("Copy(Toolbar As Toolbar, Before As Long)", (o, a) => CommandBarControlObject.Of(o.Excel, o.Command).Call("Copy", new CommandBarObject(o.Excel, o.To(a)), a[1]));
        t.Method("Move(Toolbar As Toolbar, Before As Long)", (o, a) =>
        {
            o.To(a).Put(o.Command, a[1].ToInt32() - 1);
            o.Tell();
        });
        t.Method("Delete", o =>
        {
            o.Command.Bar!.Remove(o.Command);
            o.Tell();
        });
        t.Inherits(Shared);
    });

    ExcelCommand Command => command.Bar == null ? throw ExcelErrors.Deleted() : command;

    ExcelCommandBar To(VbaArguments a) => a.Object<ToolbarObject>(0)?.Bar ?? throw ExcelErrors.Mismatch();

    void Change(Action<ExcelCommand> change)
    {
        change(Command);
        Tell();
    }

    public override VbaType Type => Described;

    public override object Identity => (command, "ToolbarButton");

    public override object KeptBy => command;

    public override VbaObject? Parent => new ToolbarObject(Excel, Command.Bar!);
}

/// <summary>Assistant: the figure of Office 97 to 2003 that gave advice. It is there and never seen (measured).</summary>
sealed class AssistantObject(ExcelApplication excel) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<AssistantObject>("Assistant", t =>
    {
        t.Get("Visible As Boolean", _ => false);
        t.Let("Visible As Boolean", (_, _) => { });
        t.Kept("Top, Left", "Long", 0);
        t.Kept("Animation As MsoAnimationType", 1);
        t.Kept("BalloonError As MsoBalloonErrorType", 0);
        t.Kept("Reduced, AssistWithHelp, AssistWithWizards, AssistWithAlerts, MoveWhenInTheWay, Sounds, FeatureTips, MouseTips, KeyboardShortcutTips, HighPriorityTips, TipOfDay, GuessHelp, SearchWhenProgramming, On", "Boolean", false);
        t.Kept("FileName As String", "");
        t.Get("Name As String", _ => "");
        t.Get("Item As String", _ => "");
        t.Default("Item");
        t.Method("Move(xLeft As Long, yTop As Long)", (_, _) => { });
        t.Method("Help", _ => { });
        t.Method("ResetTips", _ => { });
        t.Harmless("Visible, Name, Item, Move, Help, ResetTips");
        t.Refused("NewBalloon, DoAlert, StartWizard, EndWizard, ActivateWizard", "belongs to the Assistant, which Office has no more");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}
