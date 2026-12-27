using FreeSlate;
using FreeSlate.Vba;
using FreeSlate.Xlsx;

namespace XlsxCheck.Vba;

/// <summary>
/// What macros of Excel 4 show and what the user does with it: dialogs from tables (DIALOG.BOX), menus and toolbars, commands with a question mark. Excel keeps menus and toolbars for its user and
/// waits for one at dialogs, so it was asked none of this; what it says of the other commands is in questions/vba/macrorest.
/// </summary>
public sealed class MacroSheetScreenSteps : SmallSteps
{
    public override string Name => "macro-sheet-screens";

    public override void Run(string folder)
    {
        foreach (var steps in new[] { Dialogs, Lists, Menus, Toolbars, Questions, Unwritten })
        {
            try
            {
                steps();
            }
            catch (Exception e)
            {
                Is("the steps go through", "", e.ToString());
            }
        }
    }

    /// <summary>Commands no help of Excel ever told of, but its list of names.</summary>
    void Unwritten()
    {
        using var book = Workbook.Create("Data");
        var excel = new ExcelApplication(new Host(null));
        excel.Open(book);
        excel.EnableMacros(book);
        string Say(string text) => excel.Object.Call("ExecuteExcel4Macro", text).ToText();
        string Printed() => string.Join(' ', book.Sheets[0].PrintArea.Select(a => a.ToMarkup()));
        Say("SELECT(!R1C1:R2C2)");
        Say("SET.PRINT.AREA()");
        Say("SELECT(!R5C1:R6C2)");
        Is("cells more to print", ("True", "A1:B2 A5:B6"), (Say("ADD.PRINT.AREA()"), Printed()));
        Is("all to print", ("True", ""), (Say("RM.PRINT.AREA()"), Printed()));
    }

    /// <summary>A host whose user does what a step says as soon as a dialog is shown.</summary>
    sealed class Host(Func<FormWindow, Task>? user) : IExcelHost
    {
        public VbaMemoryFiles Disk { get; } = new();

        public VbaFiles? Files => Disk;

        public Task Work { get; private set; } = Task.CompletedTask;

        public List<string> Told { get; } = [];

        public void ShowForm(FormWindow window)
        {
            if (user == null)
                throw new VbaException(70, "Permission denied");
            Told.Add(string.Create(System.Globalization.CultureInfo.InvariantCulture, $"{window.Title} {window.Width:0}x{window.Height:0}"));
            Work = UseAsync(window);
        }

        async Task UseAsync(FormWindow window)
        {
            await Task.Yield();
            await user!(window);
        }

        public ValueTask<bool> ShowDialog(ExcelApplication application, int dialog, IReadOnlyList<VbaValue> arguments)
        {
            Told.Add($"dialog {dialog} {string.Join(' ', arguments.Select(a => a.IsMissing ? "-" : a.ToText()))}");
            return new(true);
        }

        public ValueTask<VbaMessageButton> ShowMessage(VbaMessage message)
        {
            Told.Add(message.Text);
            return new(VbaMessageButton.Ok);
        }
    }

    static (ExcelApplication Excel, Workbook Book, Worksheet Macros, Host Host) Make(Func<FormWindow, Task>? user, params string[] formulas)
    {
        var host = new Host(user);
        var excel = new ExcelApplication(host);
        var book = Workbook.Create("Data");
        var sheet = book.AddMacroSheet();
        for (var i = 0; i < formulas.Length; i++)
            sheet.SetFormula(i, 0, formulas[i]);
        book.Names.Set("Go", $"={sheet.Name}!$A$1");
        excel.Open(book);
        return (excel, book, sheet, host);
    }

    static string Run(ExcelApplication excel, string macro = "Go")
    {
        var value = excel.RunAsync(macro).AsTask().WaitAsync(TimeSpan.FromSeconds(20)).GetAwaiter().GetResult();
        return value.IsError ? "error" : value.ToText();
    }

    static void Table(Worksheet sheet, params object?[][] rows)
    {
        for (var r = 0; r < rows.Length; r++)
        {
            for (var c = 0; c < rows[r].Length; c++)
            {
                switch (rows[r][c])
                {
                    case string text:
                        sheet.SetValue(r, 3 + c, text);
                        break;
                    case int number:
                        sheet.SetValue(r, 3 + c, number);
                        break;
                    case bool flag:
                        sheet.SetValue(r, 3 + c, flag);
                        break;
                }
            }
        }
    }

    /// <summary>Presses in the middle of an item, by its place and size in the units of the table.</summary>
    static async Task ClickAsync(FormWindow window, double x, double y, double width = 80, double height = 18)
    {
        var (left, top) = ((x + width / 2) * 0.75, y + height / 2);
        await window.PressAsync(left, top);
        await window.ReleaseAsync(left, top);
    }

    static async Task TypeAsync(FormWindow window, string text)
    {
        await window.TextAsync(text);
    }

    void Dialogs()
    {
        // The dialog, a text, a box for text, one for a number, a check box, two options in a group, OK and Cancel.
        object?[][] table =
        [
            [null, null, null, 300, 200, "Who?", null],
            [5, 10, 10, 60, 12, "&Name:", null],
            [6, 80, 8, 120, 18, null, "Ann"],
            [8, 80, 32, 60, 18, null, 7],
            [13, 80, 60, 120, 14, "&Known", true],
            [11, null, null, null, null, null, 2],
            [12, 80, 80, 100, 14, "&First", null],
            [12, 80, 96, 100, 14, "&Second", null],
            [1, 210, 8, 80, 20, "OK", null],
            [2, 210, 34, 80, 20, "Cancel", null],
        ];
        string Shown(Func<FormWindow, Task> user, out Worksheet macros, out Host host, Action<Worksheet>? prepare = null)
        {
            var (excel, book, sheet, made) = Make(user, "=DIALOG.BOX(D1:J10)", "=RETURN(A1)");
            Table(sheet, table);
            prepare?.Invoke(sheet);
            var result = Run(excel);
            made.Work.WaitAsync(TimeSpan.FromSeconds(20)).GetAwaiter().GetResult();
            (macros, host) = (sheet, made);
            return result;
        }
        static string Column(Worksheet sheet) => string.Join(' ', Enumerable.Range(0, 10).Select(r => sheet[r, 9].ToString() is { Length: > 0 } text ? text : "-"));

        Is("the button that ends it", "8", Shown(w => ClickAsync(w, 210, 8), out var macros, out var host));
        Is("its window", "Who? 225x200", host.Told[0]);
        Is("what the last column has", "8 - Ann 7 TRUE 2 - - - -", Column(macros));
        Is("the button that cancels", "False", Shown(w => ClickAsync(w, 210, 34), out macros, out _));
        Is("nothing changed", "- - Ann 7 TRUE 2 - - - -", Column(macros));
        Is("Esc", "False", Shown(async w => await w.KeyAsync(27), out _, out _));
        Is("Enter", "8", Shown(async w => await w.KeyAsync(13), out _, out _));
        Is("typed and chosen", "8", Shown(async w =>
        {
            await w.KeyAsync(35);
            await TypeAsync(w, "a B");
            await ClickAsync(w, 80, 60, 20, 14);
            await ClickAsync(w, 80, 80, 20, 14);
            await w.KeyAsync(13);
        }, out macros, out _));
        Is("what it became", "8 - Anna B 7 FALSE 1 - - - -", Column(macros));
        Is("a number that is none", "False", Shown(async w =>
        {
            await ClickAsync(w, 80, 32, 60);
            await TypeAsync(w, "x");
            await w.KeyAsync(13);
            await w.KeyAsync(27);
        }, out _, out host));
        Is("which was said", 2, host.Told.Count);
        // An item with 100 more ends the dialog at once, and the macro may show it again.
        Is("one that goes back to the macro", "4", Shown(w => ClickAsync(w, 80, 60, 20, 14), out _, out _, s => s.SetValue(4, 3, 113)));
        // One with 200 more does nothing.
        Is("one that is dimmed", "8", Shown(async w =>
        {
            await ClickAsync(w, 80, 60, 20, 14);
            await w.KeyAsync(13);
        }, out macros, out _, s => s.SetValue(4, 3, 213)));
        Is("it kept its value", "TRUE", macros[4, 9].ToString());
        var (other, _, plain, _) = Make(null, "=DIALOG.BOX(D1:E2)", "=RETURN(A1)");
        Is("a table that is none", "False", Run(other));
    }

    void Lists()
    {
        object?[][] table =
        [
            [null, null, null, 300, 200, "Pick", null],
            [6, 10, 10, 120, 18, null, null],
            [16, 10, 32, 120, 60, "R1C2:R4C2", 2],
            [21, 150, 10, 120, 80, "R1C2:R4C2", 3],
            [15, 150, 40, 120, 60, "R1C2:R4C2", null],
            [1, 210, 120, 80, 20, "OK", null],
        ];
        var (excel, book, sheet, host) = Make(async w =>
        {
            // The second line of the last list, the first of the linked one.
            await ClickAsync(w, 150, 40 + 12, 60, 12);
            await ClickAsync(w, 10, 32, 60, 12);
            await w.KeyAsync(13);
        }, "=DIALOG.BOX(D1:J6)", "=RETURN(A1)");
        Table(sheet, table);
        foreach (var (row, text) in new[] { "red", "green", "blue", "gray" }.Index())
            sheet.SetValue(row, 1, text);
        Is("a dialog with lists", "5", Run(excel));
        Is("what was chosen", "red 1 3 2", $"{sheet[1, 9]} {sheet[2, 9]} {sheet[3, 9]} {sheet[4, 9]}");
        // What stands in an array goes back as one.
        var (again, _, _, _) = Make(async w => await w.KeyAsync(13), "=SET.NAME(\"t\",{0,0,0,200,100,\"One\",0;6,10,10,100,18,\"\",\"abc\";1,10,40,80,18,\"OK\",0})", "=SET.NAME(\"changed\",DIALOG.BOX(t))", "=RETURN(INDEX(changed,2,7))");
        Is("a table in an array", "abc", Run(again));
    }

    void Menus()
    {
        var (excel, book, sheet, host) = Make(null, "=ADD.MENU(1,D1:G3)", "=ADD.COMMAND(1,\"Tools of mine\",I1:L1)", "=CHECK.COMMAND(1,\"Tools of mine\",\"Third\",TRUE)", "=ENABLE.COMMAND(1,\"Tools of mine\",1,FALSE)",
            "=RENAME.COMMAND(1,\"Tools of mine\",2,\"Other\")", "=RETURN(A2)");
        foreach (var (at, text) in new (string, string)[] { ("D1", "Tools of &mine"), ("D2", "&First..."), ("E2", "Do"), ("G2", "Does it"), ("D3", "Second"), ("E3", "Do"), ("I1", "Third"), ("J1", "Do") })
            sheet[at] = text;
        sheet.SetFormula("N1", "=SET.VALUE(N5,N5+1)");
        sheet.SetFormula("N2", "=RETURN()");
        book.Names.Set("Do", $"={sheet.Name}!$N$1");
        book.ActiveSheet = book.Sheets[0];
        Is("where the command stands", "3", Run(excel));
        var bar = excel.CommandBars.First(b => b.Kind == ExcelCommandBarKind.MenuBar);
        var menu = bar.Commands[^1];
        Is("the menu", "Tools of &mine", menu.Caption);
        Is("its commands", "&First... 0 False|Other 0 True|Third -1 True", string.Join('|', menu.Menu!.Commands.Select(c => $"{c.Caption} {c.State} {c.IsEnabled}")));
        excel.ClickAsync(menu.Menu.Commands[1]).AsTask().GetAwaiter().GetResult();
        Is("the user chooses one", "1", sheet["N5"].ToString());
        Is("asked for by its name", "2 Third #N/A", $"{Say(excel, "GET.BAR(1,\"Tools of mine\",\"other\")")} {Say(excel, "GET.BAR(1,\"Tools of mine\",3)")} {Say(excel, "GET.BAR(1,\"Tools of mine\",9)")}");
        Is("taken away", "True True #N/A", $"{Say(excel, "DELETE.COMMAND(1,\"Tools of mine\",\"Third\")")} {Say(excel, "DELETE.MENU(1,\"Tools of mine\")")} {Say(excel, "GET.BAR(1,\"Tools of mine\")")}");
        Is("a bar of its own", "13 True 13 True 10", $"{Say(excel, "ADD.BAR()")} {Say(excel, "SHOW.BAR(13)")} {Say(excel, "GET.BAR()")} {Say(excel, "DELETE.BAR(13)")} {Say(excel, "GET.BAR()")}");
        Is("a bar nobody has", "#VALUE!", Say(excel, "SHOW.BAR(20)"));
    }

    static string Say(ExcelApplication excel, string text)
    {
        var value = excel.Object.Call("ExecuteExcel4Macro", text);
        return value.IsError ? value.ErrorNumber switch { 2042 => "#N/A", 2015 => "#VALUE!", _ => value.ErrorNumber.ToString() } : value.ToText();
    }

    void Toolbars()
    {
        var (excel, book, sheet, host) = Make(null, "=ADD.TOOLBAR(\"Mine\",{211,\"Do\",FALSE,TRUE,59,\"Tip\"})", "=ADD.TOOL(\"Mine\",2,D1:L2)", "=SHOW.TOOLBAR(\"Mine\",TRUE,5,100,50,200)", "=PRESS.TOOL(\"Mine\",1,TRUE)",
            "=ENABLE.TOOL(\"Mine\",3,FALSE)", "=RETURN(GET.TOOLBAR(7,\"Mine\"))");
        sheet.SetFormula("N1", "=SET.VALUE(N5,N5+1)");
        sheet.SetFormula("N2", "=RETURN()");
        book.Names.Set("Do", $"={sheet.Name}!$N$1");
        sheet["D1"] = 0;
        sheet["D2"] = 212;
        sheet["E2"] = "Do";
        Is("a toolbar", "True", Run(excel));
        var bar = excel.CommandBars.First(b => b.Name == "Mine");
        Is("where it lies", "Floating 100 50 True", $"{(bar.Position == 4 ? "Floating" : bar.Position.ToString())} {Say(excel, "GET.TOOLBAR(2,\"Mine\")")} {Say(excel, "GET.TOOLBAR(3,\"Mine\")")} {bar.IsVisible}");
        Is("its buttons", 3, bar.Commands.Count);
        Is("down and dimmed", "-1 False", $"{bar.Commands[0].State} {bar.Commands[2].IsEnabled}");
        excel.ClickAsync(bar.Commands[0]).AsTask().GetAwaiter().GetResult();
        Is("the user presses one", "1", sheet["N5"].ToString());
        Is("asked for", "True False Do", $"{Say(excel, "GET.TOOL(3,\"Mine\",1)")} {Say(excel, "GET.TOOL(4,\"Mine\",3)")} {Say(excel, "GET.TOOL(2,\"Mine\",3)")}");
        Is("moved and taken away", "True True 1", $"{Say(excel, "MOVE.TOOL(\"Mine\",1,\"Mine\",3)")} {Say(excel, "DELETE.TOOL(\"Mine\",1)")} {bar.Commands.Count(c => c.State == -1)}");
        Is("the bar taken away", "True #VALUE!", $"{Say(excel, "DELETE.TOOLBAR(\"Mine\")")} {Say(excel, "SHOW.TOOLBAR(\"Mine\",TRUE)")}");
    }

    void Questions()
    {
        // The dialogs of Excel's own commands are the host's; a command that has none does what it says without the sign.
        var (excel, _, _, host) = Make(null, "=FORMULA.FIND?(\"x\",1)", "=RETURN(FORMAT.NUMBER?())");
        Is("a command with a question mark", "True", Run(excel));
        Is("which dialogs it asked for", "dialog 64 x 1|dialog 42 ", string.Join('|', host.Told));
        Is("one without a dialog", "True", Say(excel, "SELECT?(\"R3C3\")"));
        Is("what it did", "C3", excel.ActiveSheet!.Selection[0].ToString());
    }
}
