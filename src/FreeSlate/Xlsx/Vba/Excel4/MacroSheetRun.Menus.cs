using FreeSlate.Vba;
using static FreeSlate.Xlsx.Vba.MemberCalls;

namespace FreeSlate.Xlsx.Vba;

// The commands of macro sheets for menus and toolbars. What they put there lies on the command bars that macros in VBA have, and the host shows it. These are done as they are described: in Excel
// they change what the user keeps, so nothing of them was tried there.
sealed partial class MacroSheetRun
{
    const string MenuCommands = "ADD.BAR SHOW.BAR DELETE.BAR ADD.MENU DELETE.MENU ADD.COMMAND DELETE.COMMAND CHECK.COMMAND ENABLE.COMMAND RENAME.COMMAND "
        + "ADD.TOOL ADD.TOOLBAR ASSIGN.TO.TOOL DELETE.TOOL DELETE.TOOLBAR ENABLE.TOOL PRESS.TOOL MOVE.TOOL COPY.TOOL PASTE.TOOL RESET.TOOL RESET.TOOLBAR SHOW.TOOLBAR CUSTOMIZE.TOOLBAR";

    /// <summary>The numbers of Excel's own menu bars go up to 12; those of macros follow.</summary>
    const int FirstOwnBar = 13, MostOwnBars = 15;

    /// <summary>The toolbars of Excel 5 by their numbers.</summary>
    static readonly string[] toolbars = ["Standard", "Formatting", "PivotTable", "Chart", "Drawing", "TipWizard", "Forms", "Stop Recording", "Visual Basic", "Formula Auditing", "WorkGroup", "Microsoft", "Full Screen"];

    bool InGerman => excel.Culture.Language.Name == "de";

    void TellBars() => excel.Host.SettingChanged(excel, "CommandBars");

    async ValueTask<VbaValue?> MenuCommandAsync(string name, Arguments a)
    {
        switch (name)
        {
            case "ADD.BAR":
                {
                    // With a number one of Excel's own is as it was.
                    if (a.Has(0))
                    {
                        ExcelBars.Fill(Bar(await a.Whole(0)), InGerman);
                        TellBars();
                        return VbaValue.Double(await a.Whole(0));
                    }
                    if (excel.NumberedBars.Count >= MostOwnBars)
                        throw ExcelErrors.Invalid();
                    var number = Enumerable.Range(FirstOwnBar, MostOwnBars).First(n => !excel.NumberedBars.ContainsKey(n));
                    var bar = new ExcelCommandBar("MenuBar" + (number - FirstOwnBar + 1), ExcelCommandBarKind.MenuBar, false, 1);
                    excel.Bars.Add(bar);
                    excel.NumberedBars[number] = bar;
                    TellBars();
                    return VbaValue.Double(number);
                }
            case "SHOW.BAR":
                {
                    var shown = a.Has(0) ? Bar(await a.Whole(0)) : excel.Bars[OpenChart != null ? 1 : 0];
                    foreach (var other in excel.Bars.Where(b => b.Kind == ExcelCommandBarKind.MenuBar))
                        other.IsVisible = other == shown;
                    TellBars();
                    return true;
                }
            case "DELETE.BAR":
                {
                    var number = await a.Whole(0);
                    if (!excel.NumberedBars.Remove(number, out var bar))
                        throw ExcelErrors.Invalid();
                    await Do(new MenuBarObject(excel, bar), "Delete");
                    return true;
                }
            case "ADD.MENU":
                {
                    // bar_num, menu_ref, position1, position2
                    var bar = Bar(await a.Whole(0));
                    var into = a.Has(3) ? Inside(bar, await a.Value(2)) : bar;
                    var place = Before(into, a.Has(3) ? await a.Value(3) : a.Has(2) ? await a.Value(2) : VbaValue.Missing);
                    var rows = Rows(await a.At(1));
                    if (rows.Count == 1 && rows[0].Length == 1)
                    {
                        // The name of one of Excel's own brings it back.
                        into.Put(Own(rows[0][0], ExcelCommandKind.Popup), place);
                    }
                    else
                    {
                        var menu = new ExcelCommand(ExcelCommandKind.Popup, caption: rows[0][0]);
                        into.Put(menu, place);
                        foreach (var row in rows.Skip(1))
                            Append(menu.Menu!, row, menu.Menu!.Commands.Count);
                    }
                    TellBars();
                    return VbaValue.Double(place + 1);
                }
            case "ADD.COMMAND":
                {
                    // bar_num, menu, command_ref, position1, position2
                    var into = Menu(await a.Whole(0), await a.Value(1));
                    if (a.Has(4))
                        into = Inside(into, await a.Value(3));
                    var place = Before(into, a.Has(4) ? await a.Value(4) : a.Has(3) ? await a.Value(3) : VbaValue.Missing);
                    var at = place;
                    foreach (var row in Rows(await a.At(2)))
                    {
                        if (row.Length == 1 && row[0] != "-")
                            into.Put(Own(row[0], ExcelCommandKind.Button), at++);
                        else
                            Append(into, row, at++);
                    }
                    TellBars();
                    return VbaValue.Double(place + 1);
                }
            case "DELETE.MENU":
                {
                    var bar = Bar(await a.Whole(0));
                    var menu = Command(bar, await a.Value(1));
                    var gone = a.Has(2) ? Command(menu.Menu ?? throw ExcelErrors.Invalid(), await a.Value(2)) : menu;
                    gone.Bar!.Remove(gone);
                    TellBars();
                    return true;
                }
            case "DELETE.COMMAND":
                {
                    var command = await CommandOfAsync(a, 3);
                    command.Bar!.Remove(command);
                    TellBars();
                    return true;
                }
            case "CHECK.COMMAND":
                (await CommandOfAsync(a, 4)).State = await a.Flag(3) ? -1 : 0;
                TellBars();
                return true;
            case "ENABLE.COMMAND":
                {
                    // 0 for the command is the whole menu. Excel's own commands stay as they are.
                    var command = a.Has(2) && (await a.Value(2)) is { IsText: false } number && number.ToInt32() == 0 && !a.Has(4) ? Command(Bar(await a.Whole(0)), await a.Value(1)) : await CommandOfAsync(a, 4);
                    if (command.IsBuiltIn)
                        throw ExcelErrors.Invalid();
                    command.IsEnabled = await a.Flag(3);
                    TellBars();
                    return true;
                }
            case "RENAME.COMMAND":
                {
                    var command = a.Has(2) && (await a.Value(2)) is { IsText: false } number && number.ToInt32() == 0 && !a.Has(4) ? Command(Bar(await a.Whole(0)), await a.Value(1)) : await CommandOfAsync(a, 4);
                    command.Caption = await a.Text(3);
                    TellBars();
                    return true;
                }

            // ---- Toolbars
            case "ADD.TOOLBAR":
                {
                    var bar = (ToolbarObject)(await Do(Part(excel.Object, "Toolbars"), "Add", await a.Text(0))).AsObject!;
                    if (a.Has(1))
                        await ToolsAsync(bar.Bar, 0, await a.At(1));
                    TellBars();
                    return true;
                }
            case "ADD.TOOL":
                {
                    var bar = Toolbar(await a.Value(0));
                    await ToolsAsync(bar, Math.Clamp(await a.Whole(1, 1) - 1, 0, bar.Commands.Count), await a.At(2));
                    TellBars();
                    return true;
                }
            case "DELETE.TOOLBAR":
                await Do(new ToolbarObject(excel, Toolbar(await a.Value(0))), "Delete");
                return true;
            case "RESET.TOOLBAR":
                await Do(new ToolbarObject(excel, Toolbar(await a.Value(0))), "Reset");
                return true;
            case "SHOW.TOOLBAR":
                {
                    // bar_id, visible, dock, x_pos, y_pos, width, protect
                    var bar = new ToolbarObject(excel, Toolbar(await a.Value(0)));
                    await Put(bar, "Visible", await a.Flag(1, true));
                    if (a.Has(2))
                        await Put(bar, "Position", await a.Whole(2) switch { 1 => -4160, 2 => -4131, 3 => -4152, 4 => -4107, _ => 5 });
                    await PutEach(bar, a, 3, "Left", "Top", "Width");
                    return true;
                }
            case "ASSIGN.TO.TOOL":
                excel.SetMacroFor(await ToolAsync(a), "OnAction", a.Has(2) ? Called(await a.At(2)) : "", FrontBook);
                TellBars();
                return true;
            case "DELETE.TOOL":
                {
                    var tool = await ToolAsync(a);
                    tool.Bar!.Remove(tool);
                    TellBars();
                    return true;
                }
            case "ENABLE.TOOL":
                (await ToolAsync(a)).IsEnabled = await a.Flag(2, true);
                TellBars();
                return true;
            case "PRESS.TOOL":
                (await ToolAsync(a)).State = await a.Flag(2) ? -1 : 0;
                TellBars();
                return true;
            case "MOVE.TOOL":
                {
                    // from_bar_id, from_bar_position, to_bar_id, to_bar_position, copy, width
                    var tool = await ToolAsync(a);
                    if (!a.Has(2) && !a.Has(5))
                        throw ExcelErrors.Invalid();
                    if (a.Has(2))
                    {
                        var to = Toolbar(await a.Value(2));
                        await Do(new ToolbarButtonObject(excel, tool), await a.Flag(4) ? "Copy" : "Move", new ToolbarObject(excel, to), await a.Whole(3, to.Commands.Count + 1));
                    }
                    if (a.Has(5))
                        await Put(new ToolbarButtonObject(excel, tool), "Width", await a.Whole(5));
                    TellBars();
                    return true;
                }
            case "COPY.TOOL":
                excel.CopiedFace = (await ToolAsync(a)).FaceId;
                return true;
            case "PASTE.TOOL":
                (await ToolAsync(a)).FaceId = excel.CopiedFace;
                TellBars();
                return true;
            case "RESET.TOOL":
                {
                    var tool = await ToolAsync(a);
                    if (tool.IsBuiltIn)
                        tool.FaceId = tool.Id;
                    TellBars();
                    return true;
                }
            case "CUSTOMIZE.TOOLBAR":
                await excel.Host.DoCommand(excel, "CustomizeToolbar");
                return true;
            default:
                return null;
        }
    }

    // ---- Bars and commands by their numbers and names

    /// <summary>A bar of menus by its number: 1 to 6 those of Excel 4, 10 to 12 those of Excel 5, of which only the one for sheets and the one for charts are left.</summary>
    ExcelCommandBar Bar(int number) => number switch
    {
        1 or 5 or 10 => excel.Bars[0],
        2 or 6 or 11 => excel.Bars[1],
        3 or 4 or 12 => excel.OldBars[number % 7],
        _ => excel.NumberedBars.TryGetValue(number, out var bar) && !bar.IsDeleted ? bar : throw ExcelErrors.Invalid(),
    };

    /// <summary>The commands of a menu: of one on a bar, or of a context menu, whose bars have the numbers 7 to 9.</summary>
    ExcelCommandBar Menu(int bar, VbaValue menu)
    {
        if (bar is >= 7 and <= 9)
        {
            // Cells and columns and what else there is on sheets, then objects on them, then the pieces of charts.
            var number = menu.ToInt32();
            return MenuObject.Shortcut(excel, bar switch { 7 => number <= 2 ? number : number - 1, 8 => 13 + number, _ => 16 + number }).Content;
        }
        return Command(Bar(bar), menu).Menu ?? throw ExcelErrors.Invalid();
    }

    static ExcelCommandBar Inside(ExcelCommandBar bar, VbaValue menu) => Command(bar, menu).Menu ?? throw ExcelErrors.Invalid();

    /// <summary>A command by its place or its name, whose points and sign for the key do not matter.</summary>
    static ExcelCommand Command(ExcelCommandBar bar, VbaValue which) => Find(bar, which) is { } found ? found : throw ExcelErrors.Invalid();

    static ExcelCommand? Find(ExcelCommandBar bar, VbaValue which)
    {
        if (OldMenuPart.Of(which, bar.Commands) is >= 0 and var place && place < bar.Commands.Count)
            return bar.Commands[place];
        return which.IsText ? bar.Commands.FirstOrDefault(c => Plainly(c.Caption).Equals(Plainly(which.ToText()), StringComparison.CurrentCultureIgnoreCase)) : null;
    }

    static string Plainly(string caption) => caption.Replace("&", "", StringComparison.Ordinal).Split('\t')[0].TrimEnd('.', '\u2026', ' ');

    /// <summary>The place before a command, behind all where nothing is said.</summary>
    static int Before(ExcelCommandBar bar, VbaValue which) => which.IsMissing ? bar.Commands.Count : bar.Commands.ToList().IndexOf(Command(bar, which));

    /// <summary>The command of a bar's menu that the second and third argument name, and another one for those in a menu within.</summary>
    async ValueTask<ExcelCommand> CommandOfAsync(Arguments a, int inside)
    {
        var command = Command(Menu(await a.Whole(0), await a.Value(1)), await a.Value(2));
        return a.Has(inside) ? Command(command.Menu ?? throw ExcelErrors.Invalid(), await a.Value(inside)) : command;
    }

    /// <summary>The rows of a table of commands, in cells or an array, as texts.</summary>
    static List<string[]> Rows(VbaValue given)
    {
        if (given.AsObject is RangeObject cells)
            given = cells.Call("Value");
        if (given.AsArray is not { } all)
            return [[given.ToText()]];
        static string Told(VbaValue value) => value.IsError || value.IsNull ? "" : value.ToText();
        if (all.Rank == 1)
            return [[.. Enumerable.Range(all.Lower(), all.Length).Select(i => Told(all[i]))]];
        return [.. Enumerable.Range(all.Lower(), all.Upper() - all.Lower() + 1).Select(r => Enumerable.Range(all.Lower(1), all.Upper(1) - all.Lower(1) + 1).Select(c => Told(all[r, c])).ToArray())];
    }

    /// <summary>One of Excel's own commands by its name, as it is after it was taken away.</summary>
    ExcelCommand Own(string text, ExcelCommandKind kind)
    {
        var called = Plainly(text);
        foreach (var (id, english, german) in ExcelBars.Captions)
        {
            if ((Plainly(InGerman ? german : english).Equals(called, StringComparison.OrdinalIgnoreCase) || Plainly(english).Equals(called, StringComparison.OrdinalIgnoreCase))
                && ExcelBars.MakeCommand(id, InGerman) is var known && known.Kind == kind)
                return known;
        }
        throw ExcelErrors.Invalid();
    }

    /// <summary>A command from a row of a table: its name, its macro, a key (of the Macintosh alone), the text for the status bar, help.</summary>
    void Append(ExcelCommandBar to, string[] row, int place)
    {
        // "-" is a line above the next one.
        var command = new ExcelCommand(ExcelCommandKind.Button, caption: row[0]);
        if (row.Length > 1 && row[1].Length > 0)
            excel.SetMacroFor(command, "OnAction", row[1], FrontBook);
        if (row.Length > 3)
            command.Description = row[3];
        to.Put(command, place);
    }

    /// <summary>What a macro is called that an argument means: its name, or the cell it begins in.</summary>
    static string Called(VbaValue macro) => macro.AsObject is RangeObject cells ? cells.Sheet.Workbook.Culture.SheetName(cells.Sheet.Name) + "!" + cells.Sheet.Address(cells.Area, true, true, ReferenceStyle.R1C1, culture: Culture.EnUS) : macro.ToText();

    ExcelCommandBar Toolbar(VbaValue which)
    {
        var name = which.IsText ? which.ToText() : which.ToInt32() is >= 1 and var number && number <= toolbars.Length ? toolbars[number - 1] : throw ExcelErrors.Invalid();
        return excel.Bars.Find(b => b.Kind == ExcelCommandBarKind.Toolbar && b.Name.Equals(name, StringComparison.CurrentCultureIgnoreCase)) ?? throw ExcelErrors.Invalid();
    }

    /// <summary>A button by its toolbar and its place, a gap being one as well.</summary>
    async ValueTask<ExcelCommand> ToolAsync(Arguments a)
    {
        var bar = Toolbar(await a.Value(0));
        return await a.Whole(1) is >= 1 and var place && place <= bar.Commands.Count ? bar.Commands[place - 1] : throw ExcelErrors.Invalid();
    }

    /// <summary>Buttons: a number, or a table with their number, macro, whether they are down and can be pressed, their face, and what the status bar and the tip say; 0 is a gap.</summary>
    async ValueTask ToolsAsync(ExcelCommandBar bar, int place, VbaValue given)
    {
        var buttons = Part(new ToolbarObject(excel, bar), "ToolbarButtons");
        foreach (var row in Rows(given))
        {
            string At(int column) => column < row.Length ? row[column] : "";
            var id = int.TryParse(At(0), System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out var number) ? number : 0;
            bool Says(string text, bool usual) => text.Length == 0 ? usual : text is "1" || text.Equals("True", StringComparison.OrdinalIgnoreCase) || text.Equals(excel.Culture.Logical(true), StringComparison.OrdinalIgnoreCase);
            await Do(buttons, "Add", id, ++place <= bar.Commands.Count ? place : VbaValue.Missing, At(1).Length > 0 ? At(1) : VbaValue.Missing, Says(At(2), false), Says(At(3), true), At(5));
            if (At(8).Length > 0)
                bar.Commands[place - 1].Text = At(8);
        }
    }

    // ---- What there is to know

    async ValueTask<VbaValue> BarFactAsync(string name, Arguments a)
    {
        var na = VbaValue.Error(2042);
        switch (name)
        {
            case "GET.BAR":
                {
                    if (!a.Has(0))
                        return VbaValue.Double(excel.Bars[1].IsVisible ? 11 : excel.NumberedBars.FirstOrDefault(b => b.Value.IsVisible) is { Value: not null } own ? own.Key : 10);
                    // A text gives the place, a number the text; the last argument that is there says of what.
                    var bar = await a.Whole(0);
                    if (!a.Has(1))
                        return na;
                    var asked = await a.Value(a.Has(3) ? 3 : a.Has(2) ? 2 : 1);
                    var among = !a.Has(2) ? Bar(bar) : !a.Has(3) ? Menu(bar, await a.Value(1)) : Command(Menu(bar, await a.Value(1)), await a.Value(2)).Menu;
                    if (among == null || Find(among, asked) is not { } found)
                        return na;
                    return asked.IsText ? VbaValue.Double(among.Commands.ToList().IndexOf(found) + 1) : found.Caption;
                }
            case "GET.TOOL":
                {
                    var bar = Toolbar(await a.Value(1));
                    if (await a.Whole(2) is not (>= 1 and var place) || place > bar.Commands.Count)
                        return na;
                    var tool = bar.Commands[place - 1];
                    return await a.Whole(0) switch
                    {
                        1 => VbaValue.Double(tool.Caption == "-" ? 0 : tool.IsBuiltIn ? tool.Id : tool.FaceId),
                        2 => excel.MacroFor(tool, "OnAction") is { Length: > 0 } macro ? macro : na,
                        3 => tool.State == -1,
                        4 => tool.IsEnabled,
                        6 => tool.Description.Length > 0 ? tool.Description : na,
                        9 => tool.Text.Length > 0 ? tool.Text : na,
                        _ => na,
                    };
                }
            default:
                {
                    var all = excel.Bars.Where(b => b.Kind == ExcelCommandBarKind.Toolbar).ToList();
                    var set = await a.Whole(0);
                    if (set is >= 8 and <= 10)
                        return all.Where(b => set == 8 || b.IsVisible && (set == 9) != (b.Name == "Full Screen")).Select(b => (VbaValue)b.Name).ToArray() is { Length: > 0 } names ? Across(names) : na;
                    var bar = Toolbar(await a.Value(1));
                    var old = new ToolbarObject(excel, bar);
                    return set switch
                    {
                        1 => bar.Commands.Count > 0 ? Across([.. bar.Commands.Select(c => VbaValue.Double(c.Caption == "-" ? 0 : c.IsBuiltIn ? c.Id : c.FaceId))]) : na,
                        2 => VbaValue.Double(old.Call("Left").ToDouble()),
                        3 => VbaValue.Double(old.Call("Top").ToDouble()),
                        4 => VbaValue.Double(old.Call("Width").ToDouble()),
                        5 => VbaValue.Double(old.Call("Height").ToDouble()),
                        6 => VbaValue.Double(bar.Position switch { 1 => 1, 0 => 2, 2 => 3, 3 => 4, _ => 5 }),
                        7 => bar.IsVisible,
                        _ => na,
                    };
                }
        }
    }
}
