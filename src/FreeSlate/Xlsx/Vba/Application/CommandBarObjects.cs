using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>CommandBars: the bars and menus of commands (<see cref="ExcelApplication.CommandBars"/>), or those of the editor of macros (VBE.CommandBars).</summary>
sealed class CommandBarsObject(ExcelApplication excel, bool ofEditor = false) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<CommandBarsObject>("CommandBars", t =>
    {
        t.Get("Count As Long", o => o.Bars.Count);
        t.Get("Item(Index) As CommandBar", (o, a) => o.Find(a[0]));
        t.Default("Item");
        t.Each(o => o.Bars.Select(b => (VbaValue)new CommandBarObject(o.Excel, b)).ToArray());
        t.Get("ActiveMenuBar As CommandBar", o => new CommandBarObject(o.Excel, o.Bars.Find(b => b.Kind == ExcelCommandBarKind.MenuBar && b.IsVisible) ?? o.Bars[0]));
        t.Get("ActionControl As CommandBarControl", o => o.Excel.Clicked is { } command ? CommandBarControlObject.Of(o.Excel, command) : VbaValue.Nothing);
        t.Method("Add([Name], [Position], [MenuBar], [Temporary]) As CommandBar", (o, a) => o.Add(a));
        t.Method("AddEx([TbidOrName], [Position], [MenuBar], [Temporary], [TbtrProtection]) As CommandBar", (o, a) => o.Add(a));
        t.Method("FindControl([Type], [Id], [Tag], [Visible]) As CommandBarControl", (o, a) => o.FindAll(a) is [var first, ..] ? CommandBarControlObject.Of(o.Excel, first) : VbaValue.Nothing);
        t.Method("FindControls([Type], [Id], [Tag], [Visible]) As CommandBarControls", (o, a) => o.FindAll(a) is { Count: > 0 } found ? new CommandBarControlsObject(o.Excel, null, found) : VbaValue.Nothing);
        t.Kept("DisplayTooltips, DisplayFonts", "Boolean", true);
        t.Kept("DisplayKeysInTooltips, LargeButtons, AdaptiveMenus, DisableCustomize, DisableAskAQuestionDropdown", "Boolean", false);
        t.Kept("MenuAnimationStyle As MsoMenuAnimation", 0);
        t.Method("ReleaseFocus", _ => { });
        t.Method("CommitRenderingTransaction(hwnd As Long)", (_, _) => { });
        t.Harmless("ReleaseFocus, CommitRenderingTransaction");
        // Commands of the ribbon by their names. Which there are only the program knows; none is refused.
        t.Method("ExecuteMso(idMso As String)", async (o, a) => { await o.Excel.Host.DoCommand(o.Excel, a[0].ToText()); });
        t.Method("GetEnabledMso(idMso As String) As Boolean", (_, _) => true);
        t.Method("GetVisibleMso(idMso As String) As Boolean", (_, _) => true);
        t.Method("GetPressedMso(idMso As String) As Boolean", (_, _) => false);
        t.Method("GetLabelMso(idMso As String) As String", (o, a) => ExcelBars.CaptionOf(a[0].ToText(), o.Excel.Culture.Language.Name == "de") ?? a[0].ToText());
        t.Method("GetScreentipMso(idMso As String) As String", (o, a) => ExcelBars.CaptionOf(a[0].ToText(), o.Excel.Culture.Language.Name == "de") ?? "");
        t.Method("GetSupertipMso(idMso As String) As String", (_, _) => "");
        t.Harmless("GetEnabledMso, GetVisibleMso, GetPressedMso, GetSupertipMso");
        t.Refused("GetImageMso", "gives a picture of Office's own, of which there are none here");
        t.Refused("IdsString, TmcGetName", "is not done here");
        t.Inherits(Shared);
    });

    List<ExcelCommandBar> Bars => ofEditor ? Excel.EditorBars : Excel.Bars;

    VbaValue Find(VbaValue index)
    {
        if ((!index.IsText || index.ToText().Length > 0) && ArgumentReading.Place(index, Bars.Count, i => Bars[i].Name) is >= 0 and var place)
            return new CommandBarObject(Excel, Bars[place]);
        // Both measured.
        throw index.IsText ? ExcelErrors.Invalid() : ExcelErrors.OutOfRange();
    }

    VbaValue Add(VbaArguments a)
    {
        // Name, Position (floating where none is given), MenuBar, Temporary
        var bars = Bars;
        var name = a.Text(0, "")!;
        if (name.Length == 0)
        {
            var number = 1;
            while (bars.Exists(b => b.Name == (name = $"Custom {number}")))
                number++;
        }
        else if (bars.Exists(b => b.Name.Equals(name, StringComparison.OrdinalIgnoreCase)))
        {
            throw ExcelErrors.Invalid();
        }
        var position = a.Whole(1, a.Flag(2, false) ? 1 : 4);
        if (position is < 0 or > 6)
            throw ExcelErrors.Invalid();
        var bar = new ExcelCommandBar(name, position == 5 ? ExcelCommandBarKind.Menu : a.Flag(2, false) || position == 6 ? ExcelCommandBarKind.MenuBar : ExcelCommandBarKind.Toolbar, false, position);
        bars.Add(bar);
        return new CommandBarObject(Excel, bar);
    }

    List<ExcelCommand> FindAll(VbaArguments a)
    {
        var found = new List<ExcelCommand>();
        foreach (var bar in Bars)
            CommandBarObject.Search(bar, a, true, found);
        // One of Excel's own that is on no bar here is made for whoever asks, so that a macro can switch it off.
        if (found.Count == 0 && !ofEditor && a.Has(1) && a[1].ToInt32() is var id && ExcelBars.NameOf(id) is { Length: > 0 } name && !char.IsAsciiDigit(name[0]) && !a.Has(2) && !a.Has(0))
        {
            var command = ExcelBars.MakeCommand(id, Excel.Culture.Language.Name == "de");
            Bars.Find(b => b.Name == "Built-in Menus")!.Put(command, int.MaxValue);
            found.Add(command);
        }
        return found;
    }

    public override VbaType Type => Described;

    public override object KeptBy => (Excel, "CommandBars", ofEditor);
}

/// <summary>CommandBar: a bar or a menu.</summary>
sealed class CommandBarObject(ExcelApplication excel, ExcelCommandBar bar) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<CommandBarObject>("CommandBar", t =>
    {
        t.Property("Name As String", o => o.Name, (o, value) => o.Bar.Name = o.Free(value.ToText()));
        t.Property("NameLocal As String", o => o.Name, (o, value) => o.Bar.Name = o.Free(value.ToText()));
        t.Get("Index As Long", o => o.Excel.BarsWith(o.Bar).IndexOf(o.Bar) + 1);
        t.Get("Type As MsoBarType", o => o.Bar.Kind switch { ExcelCommandBarKind.MenuBar => 1, ExcelCommandBarKind.Menu => 2, _ => 0 });
        t.Get("BuiltIn As Boolean", o => o.Bar.IsBuiltIn);
        t.Get("Controls As CommandBarControls", o => new CommandBarControlsObject(o.Excel, o.Bar, null));
        t.Property("Visible As Boolean", o => o.Bar.IsVisible, (o, value) =>
        {
            // Menus open by themselves, and what is not enabled is not shown (both measured).
            if (value && (o.Bar.Kind == ExcelCommandBarKind.Menu || !o.Bar.IsEnabled))
                throw Failed();
            o.Bar.IsVisible = value;
            o.Tell();
        });
        t.Property("Enabled As Boolean", o => o.Bar.IsEnabled, (o, value) =>
        {
            o.Bar.IsEnabled = value;
            o.Tell();
        });
        t.Property("Position As MsoBarPosition", o => o.Bar.Position, (o, value) => o.Bar.Position = value.ToInt32() is >= 0 and <= 4 and var place && o.Bar.Kind != ExcelCommandBarKind.Menu ? place : throw Failed());
        t.Property("Protection As MsoBarProtection", o => o.Bar.Protection, (o, value) => o.Bar.Protection = value);
        t.Kept("RowIndex As Long", -1);
        t.Kept("Context As String", "");
        t.Kept("AdaptiveMenu As Boolean", false);
        t.Kept("Height, Width, Left, Top", "Long", 0);
        t.Get("Id As Long", o => o.Bar.IsBuiltIn ? o.Excel.BarsWith(o.Bar).IndexOf(o.Bar) + 1 : 1);
        t.Get("InstanceId As Long", o => o.Number);
        t.Get("InstanceIdPtr", o => o.Number);
        t.Method("Delete", o =>
        {
            var bar = o.Bar;
            if (bar.IsBuiltIn)
                throw Failed();
            bar.IsDeleted = true;
            o.Excel.BarsWith(bar).Remove(bar);
            o.Tell();
        });
        t.Method("Reset", o =>
        {
            if (!o.Bar.IsBuiltIn)
                throw Failed();
            ExcelBars.Fill(o.Bar, o.Excel.Culture.Language.Name == "de");
            o.Tell();
        });
        t.Method("FindControl([Type], [Id], [Tag], [Visible], [Recursive]) As CommandBarControl", (o, a) =>
        {
            var found = new List<ExcelCommand>();
            Search(o.Bar, a, a.Flag(4, false), found);
            return found is [var first, ..] ? CommandBarControlObject.Of(o.Excel, first) : VbaValue.Nothing;
        });
        t.Method("ShowPopup([x], [y])", async (o, a) =>
        {
            if (o.Bar.Kind != ExcelCommandBarKind.Menu)
                throw Failed();
            await o.Excel.Host.ShowMenu(o.Excel, o.Bar, a.Has(0) ? a[0].ToDouble() : null, a.Has(1) ? a[1].ToDouble() : null);
        });
        t.RefusesRest("belongs to programs that read the screen to the user, which ask the program");
        t.Inherits(Shared);
    });

    public ExcelCommandBar Bar => bar.IsDeleted ? throw ExcelErrors.Deleted() : bar;

    /// <summary>The menu of a command has none that means something.</summary>
    string Name => Bar.Owner == null ? Bar.Name : (Excel.Culture.Language.Name == "de" ? "Untermenü  " : "Popup  ") + Number.ToString(System.Globalization.CultureInfo.InvariantCulture);

    int Number => System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(bar);

    string Free(string name) => name.Length > 0 && !Bar.IsBuiltIn && !Excel.BarsWith(bar).Exists(b => b != bar && b.Name.Equals(name, StringComparison.OrdinalIgnoreCase)) ? name : throw ExcelErrors.Invalid();

    internal void Tell() => Excel.Host.SettingChanged(Excel, "CommandBars");

    /// <summary>What Office's own parts say where something cannot be done (measured).</summary>
    public static VbaException Failed() => new(-2147467259, "The bar or the control does not take it.");

    /// <summary>The commands that are what is asked for: Type, Id, Tag, Visible.</summary>
    public static void Search(ExcelCommandBar bar, VbaArguments a, bool isDeep, List<ExcelCommand> found)
    {
        foreach (var command in bar.Commands)
        {
            if ((!a.Has(0) || a[0].ToInt32() == (int)command.Kind) && (!a.Has(1) || a[1].ToInt32() == command.Id) && (!a.Has(2) || string.Equals(a[2].ToText(), command.Tag, StringComparison.Ordinal))
                && (!a.Flag(3, false) || command.IsVisible && bar.IsVisible))
                found.Add(command);
            if (isDeep && command.Menu != null)
                Search(command.Menu, a, true, found);
        }
    }

    public override VbaType Type => Described;

    public override object Identity => bar;

    public override object KeptBy => bar;
}

/// <summary>CommandBarControls: the commands of a bar, or those a search found.</summary>
sealed class CommandBarControlsObject(ExcelApplication excel, ExcelCommandBar? bar, List<ExcelCommand>? found) : ApplicationPart(excel)
{
    public static readonly VbaType Described = VbaType.Of<CommandBarControlsObject>("CommandBarControls", t =>
    {
        t.Get("Count As Long", o => o.All.Count);
        t.Get("Item(Index) As CommandBarControl", (o, a) => o.Find(a[0]));
        t.Default("Item");
        t.Each(o => o.All.Select(c => (VbaValue)CommandBarControlObject.Of(o.Excel, c)).ToArray());
        t.Method("Add([Type], [Id], [Parameter], [Before], [Temporary]) As CommandBarControl", (o, a) => o.Add(a));
        t.Inherits(Shared);
    });

    IReadOnlyList<ExcelCommand> All => found ?? (bar!.IsDeleted ? throw ExcelErrors.Deleted() : bar.Commands);

    /// <summary>By place, or by caption with or without its "&amp;"; case does not count (measured).</summary>
    VbaValue Find(VbaValue index)
    {
        var all = All;
        var place = ArgumentReading.Place(index, all.Count, i => all[i].Caption);
        if (place < 0)
            place = ArgumentReading.Place(index, all.Count, i => all[i].ToString());
        if (place >= 0)
            return CommandBarControlObject.Of(Excel, all[place]);
        throw index.IsText ? ExcelErrors.Invalid() : index.ToInt32() == 0 ? new VbaException(-2147352565, "The index is none of the collection.") : ExcelErrors.OutOfRange();
    }

    VbaValue Add(VbaArguments a)
    {
        if (bar == null)
            throw CommandBarObject.Failed();
        var kind = (ExcelCommandKind)a.Whole(0, 1);
        if (kind is not (ExcelCommandKind.Button or ExcelCommandKind.Edit or ExcelCommandKind.DropDown or ExcelCommandKind.ComboBox or ExcelCommandKind.Popup))
            throw ExcelErrors.Invalid();
        var id = a.Whole(1, 1);
        var command = id == 1 ? new ExcelCommand(kind) { FaceId = kind == ExcelCommandKind.Button ? 1 : 0 } : ExcelBars.MakeCommand(id, Excel.Culture.Language.Name == "de");
        if (id != 1 && command.Caption.Length == 0)
            throw CommandBarObject.Failed();
        command.Parameter = a.Text(2, "")!;
        var place = a.Whole(3, All.Count + 1);
        if (place < 1 || place > All.Count + 1)
            throw ExcelErrors.Invalid();
        bar.Put(command, place - 1);
        Excel.Host.SettingChanged(Excel, "CommandBars");
        return CommandBarControlObject.Of(Excel, command);
    }

    public override VbaType Type => Described;

    public override VbaObject? Parent => bar == null ? Excel.Object : new CommandBarObject(Excel, bar);
}

/// <summary>CommandBarControl: a command, whose type is that of what it looks like.</summary>
sealed class CommandBarControlObject : ApplicationPart
{
    public static readonly VbaType Described = VbaType.Of<CommandBarControlObject>("CommandBarControl", t =>
    {
        t.Property("Caption As String", o => o.Command.Caption, (o, value) => o.Change(c => c.Caption = value.ToText()));
        t.Property("TooltipText As String", o => o.Command.Tooltip, (o, value) => o.Change(c => c.tooltip = value.ToText()));
        t.Property("DescriptionText As String", o => o.Command.Description, (o, value) => o.Change(c => c.Description = value.ToText()));
        t.Property("OnAction As String", (o, _) => o.Excel.MacroFor(o.Command, "OnAction"), (o, a, value) =>
        {
            o.Excel.SetMacroFor(o.Command, "OnAction", value.ToText(), o.Excel.BookOf(a.Caller));
        });
        t.Property("Parameter As String", o => o.Command.Parameter, (o, value) => o.Command.Parameter = value.ToText());
        t.Property("Tag As String", o => o.Command.Tag, (o, value) => o.Command.Tag = value.ToText());
        t.Property("Enabled As Boolean", o => o.Command.IsEnabled, (o, value) => o.Change(c => c.IsEnabled = value));
        t.Property("Visible As Boolean", o => o.Command.IsVisible, (o, value) => o.Change(c => c.IsVisible = value));
        t.Property("BeginGroup As Boolean", o => o.Command.BeginsGroup, (o, value) => o.Change(c => c.BeginsGroup = value));
        t.Get("BuiltIn As Boolean", o => o.Command.IsBuiltIn);
        t.Get("Id As Long", o => o.Command.Id);
        t.Get("Index As Long", o => o.Place + 1);
        t.Get("Type As MsoControlType", o => (int)o.Command.Kind);
        t.Kept("Priority As Long", 3);
        t.Kept("OLEUsage As MsoControlOLEUsage", 1);
        t.Kept("HelpContextId As Long", 0);
        t.Kept("HelpFile As String", "");
        t.Property("Width As Long", o => o.Kept("Width", o.Command.Kind == ExcelCommandKind.Button ? 23 : 100), (o, value) => o.Keep("Width", value.ToInt32()));
        t.Property("Height As Long", o => o.Kept("Height", 22), (o, value) => o.Keep("Height", value.ToInt32()));
        t.Get("Left As Long", _ => 0);
        t.Get("Top As Long", _ => 0);
        t.Get("IsPriorityDropped As Boolean", _ => false);
        t.Get("InstanceId As Long", o => o.Number);
        t.Get("InstanceIdPtr", o => o.Number);
        t.Harmless("Width, Height, Left, Top, IsPriorityDropped");
        t.Method("Execute", async (o, _) => { await o.Excel.ExecuteAsync(o.Command); });
        t.Method("Delete([Temporary])", (o, _) =>
        {
            o.Command.Bar!.Remove(o.Command);
            o.Tell();
        });
        t.Method("Copy([Bar], [Before]) As CommandBarControl", (o, a) => o.Copy(a));
        t.Method("Move([Bar], [Before]) As CommandBarControl", (o, a) =>
        {
            var command = o.Command;
            var (to, place) = o.Target(a);
            // Before a place that is behind its own, it moves up by itself when it is taken out.
            if (to == command.Bar && place > o.Place)
                place--;
            to.Put(command, place);
            o.Tell();
            return o;
        });
        t.Method("Reset", o =>
        {
            if (!o.Command.IsBuiltIn)
                throw CommandBarObject.Failed();
            var command = o.Command;
            var first = ExcelBars.MakeCommand(command.Id, o.Excel.Culture.Language.Name == "de");
            (command.Caption, command.tooltip, command.IsEnabled, command.IsVisible) = (first.Caption, null, true, true);
            o.Excel.SetMacroFor(command, "OnAction", "", null);
            o.Tell();
        });
        t.Method("SetFocus", _ => { });
        t.Harmless("SetFocus");
        t.RefusesRest("belongs to programs that read the screen to the user, which ask the program");
        t.Inherits(Shared);
    });

    public static readonly VbaType Button = VbaType.Of<CommandBarControlObject>("CommandBarButton", t =>
    {
        t.Property("FaceId As Long", o => o.Command.FaceId, (o, value) => o.Change(c => c.FaceId = value));
        t.Kept("BuiltInFace As Boolean", true);
        t.Property("Style As MsoButtonStyle", o => o.Command.Style, (o, value) => o.Change(c => c.Style = value));
        t.Property("State As MsoButtonState", o => o.Command.State, (o, value) => o.Change(c => c.State = value.ToInt32() is (-1 or 0 or 2) and var state ? state : throw CommandBarObject.Failed()));
        t.Property("ShortcutText As String", o => o.Command.Shortcut, (o, value) => o.Change(c => c.Shortcut = value.ToText()));
        t.Kept("HyperlinkType As MsoCommandBarButtonHyperlinkType", 0);
        t.Method("CopyFace", o => o.Excel.CopiedFace = o.Command.FaceId);
        t.Method("PasteFace", o => o.Change(c => c.FaceId = o.Excel.CopiedFace));
        t.Refused("Picture, Mask", "takes a picture of a program, of which there are none here");
        t.Event("Click(Ctrl As CommandBarButton, ByRef CancelDefault As Boolean)");
        t.RefusesRest("belongs to programs that read the screen to the user, which ask the program");
        t.Inherits(Described);
    });

    public static readonly VbaType ComboBox = VbaType.Of<CommandBarControlObject>("CommandBarComboBox", t =>
    {
        t.Method("AddItem(Text As String, [Index])", (o, a) =>
        {
            var list = o.List;
            var place = a.Whole(1, list.Count + 1);
            if (place < 1 || place > list.Count + 1)
                throw ExcelErrors.OutOfRange();
            list.Insert(place - 1, a[0].ToText());
            o.Tell();
        });
        t.Method("Clear", o =>
        {
            o.List.Clear();
            o.Change(c => c.Text = "");
        });
        t.Method("RemoveItem(Index As Long)", (o, a) =>
        {
            o.List.RemoveAt(o.Item(a[0]));
            o.Tell();
        });
        t.Get("ListCount As Long", o => o.List.Count);
        t.Property("List(Index As Long) As String", (o, a) => o.List[o.Item(a[0])], (o, a, value) => o.List[o.Item(a[0])] = value.ToText());
        // The chosen one by its number; 0 for none.
        t.Property("ListIndex As Long", o => o.List.IndexOf(o.Command.Text) + 1, (o, value) => o.Command.Text = value.ToInt32() == 0 ? "" : o.List[o.Item(value)]);
        t.Property("Text As String", o => o.Command.Text, (o, value) =>
        {
            // The text of a list is what is chosen (measured: 438).
            if (o.Command.Kind == ExcelCommandKind.DropDown)
                throw ExcelErrors.NoSuchMember();
            o.Change(c => c.Text = value.ToText());
        });
        t.Kept("Style As MsoComboStyle", 0);
        t.Kept("DropDownLines As Long", 0);
        t.Kept("DropDownWidth As Long", 0);
        t.Kept("ListHeaderCount As Long", -1);
        t.Event("Change(Ctrl As CommandBarComboBox)");
        t.RefusesRest("belongs to programs that read the screen to the user, which ask the program");
        t.Inherits(Described);
    });

    public static readonly VbaType Popup = VbaType.Of<CommandBarControlObject>("CommandBarPopup", t =>
    {
        t.Get("CommandBar As CommandBar", o => new CommandBarObject(o.Excel, o.Command.Menu!));
        t.Get("Controls As CommandBarControls", o => new CommandBarControlsObject(o.Excel, o.Command.Menu!, null));
        t.Kept("OLEMenuGroup As MsoOLEMenuGroup", -1);
        t.RefusesRest("belongs to programs that read the screen to the user, which ask the program");
        t.Inherits(Described);
    });

    readonly ExcelCommand command;

    CommandBarControlObject(ExcelApplication excel, ExcelCommand command) : base(excel) => this.command = command;

    public static CommandBarControlObject Of(ExcelApplication excel, ExcelCommand command) => new(excel, command);

    /// <summary>The command, which must be on a bar still.</summary>
    internal ExcelCommand Command => command.Bar is { IsDeleted: false } ? command : throw ExcelErrors.Deleted();

    /// <summary>The bar and the place a copy or the command itself is to go to: at the end where no place is given.</summary>
    (ExcelCommandBar Bar, int Place) Target(VbaArguments a)
    {
        var to = a.Object<CommandBarObject>(0)?.Bar ?? Command.Bar!;
        var place = a.Whole(1, to.Commands.Count + 1);
        return place >= 1 && place <= to.Commands.Count + 1 ? (to, place - 1) : throw ExcelErrors.Invalid();
    }

    int Place => Command.Bar!.Commands.ToList().IndexOf(command);

    int Number => System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(command);

    List<string> List => Command.Kind is ExcelCommandKind.ComboBox or ExcelCommandKind.DropDown ? command.choices : throw ExcelErrors.NoSuchMember();

    int Item(VbaValue index) => ArgumentReading.Place(index, List.Count) is >= 0 and var place ? place : throw ExcelErrors.OutOfRange();

    void Change(Action<ExcelCommand> change)
    {
        change(Command);
        Tell();
    }

    void Tell() => Excel.Host.SettingChanged(Excel, "CommandBars");

    VbaValue Copy(VbaArguments a)
    {
        var from = Command;
        var (to, place) = Target(a);
        var copy = Copied(from);
        to.Put(copy, place);
        Tell();
        return Of(Excel, copy);

        ExcelCommand Copied(ExcelCommand from)
        {
            var copy = new ExcelCommand(from.Kind, from.Id, from.Caption)
            {
                tooltip = from.tooltip, Description = from.Description, Shortcut = from.Shortcut, IsEnabled = from.IsEnabled, IsVisible = from.IsVisible, BeginsGroup = from.BeginsGroup, FaceId = from.FaceId, Style = from.Style,
                Text = from.Text, Parameter = from.Parameter, Tag = from.Tag, State = from.State,
            };
            copy.choices.AddRange(from.choices);
            Excel.CopyMacroFor(from, copy, "OnAction");
            foreach (var inside in from.Menu?.Commands ?? [])
                copy.Menu!.Put(Copied(inside), int.MaxValue);
            return copy;
        }
    }

    public override VbaType Type => command.Kind switch { ExcelCommandKind.Button => Button, ExcelCommandKind.Popup => Popup, _ => ComboBox };

    public override object Identity => command;

    public override object KeptBy => command;

    public override VbaObject? Parent => new CommandBarObject(Excel, Command.Bar!);
}
