using System.IO.Compression;
using FreeSlate;
using FreeSlate.Vba;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Vba;

/// <summary>
/// Macros of Excel 4: made with the engine on macro sheets, run by the application, by macros of modules, by names in cells and by buttons, and what keeps them from doing harm. What Excel does with such sheets is in questions/vba/macrorest.
/// </summary>
public sealed class MacroSheetSteps : SmallSteps
{
    public override string Name => "macro-sheets";

    public override void Run(string folder)
    {
        foreach (var steps in new[] { Runs, Flow, Functions, Commands, Files, Reach, Limits, Asked })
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

    sealed class Host(DateTime now) : IExcelHost
    {
        public VbaMemoryFiles Disk { get; } = new();

        public VbaFiles? Files => Disk;

        public DateTime Now => now;

        public List<string> Said { get; } = [];

        public string? Answer { get; set; } = "5";

        public bool Allows { get; init; } = true;

        public bool AllowsMacros(Workbook book, string path) => Allows;

        public ValueTask<VbaMessageButton> ShowMessage(VbaMessage message)
        {
            Said.Add(message.Text);
            return new(VbaMessageButton.Ok);
        }

        public ValueTask<string?> AskValue(ExcelQuestion question)
        {
            Said.Add(question.Text);
            return new(Answer);
        }
    }

    static string Text(byte[] file, string part)
    {
        using var zip = new ZipArchive(new MemoryStream(file));
        using var reader = new StreamReader(zip.GetEntry(part)!.Open());
        return reader.ReadToEnd();
    }

    static byte[] Part(byte[] file, string part, Func<string, string> change)
    {
        var text = change(Text(file, part));
        var stream = new MemoryStream();
        stream.Write(file);
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            zip.GetEntry(part)!.Delete();
            using var writer = new StreamWriter(zip.CreateEntry(part).Open());
            writer.Write(text);
        }
        return stream.ToArray();
    }

    /// <summary>A workbook with a macro sheet whose first column has formulas, and an application that has it open.</summary>
    static (ExcelApplication Excel, Workbook Book, Worksheet Macros, Host Host) Make(params string[] formulas)
    {
        var host = new Host(new DateTime(2024, 5, 6, 7, 8, 9));
        var excel = new ExcelApplication(host);
        var book = Workbook.Create("Data");
        var sheet = book.AddMacroSheet();
        Put(sheet, 0, "Go", formulas);
        excel.Open(book);
        return (excel, book, sheet, host);
    }

    static void Put(Worksheet sheet, int column, string name, params string[] formulas)
    {
        for (var i = 0; i < formulas.Length; i++)
        {
            if (formulas[i].StartsWith('='))
                sheet.SetFormula(i, column, formulas[i]);
            else
                sheet.SetValue(i, column, formulas[i]);
        }
        sheet.Workbook.Names.Set(name, $"={sheet.Name}!{new RangeRef(0, column, 0, column).ToString().Replace(((char)('A' + column)).ToString(), $"${(char)('A' + column)}$")}");
    }

    static VbaValue Run(ExcelApplication excel, string macro, params VbaValue[] arguments) => excel.RunAsync(macro, arguments).AsTask().GetAwaiter().GetResult();

    void Runs()
    {
        var (excel, book, macros, _) = Make("=SET.VALUE(C1,2*3)", "=RETURN(C1+1)");
        Is("the kind of the sheet", "Macro Macro1", $"{macros.Kind} {macros.Name}");
        Is("what the macro returns", "7", Run(excel, "Go").ToText());
        Is("what it left in a cell", "6", macros["C1"].ToString());
        Is("by the sheet and the cell", "7 7", $"{Run(excel, "Macro1!Go").ToText()} {Run(excel, "Macro1!R1C1").ToText()}");
        Refused<VbaException>("a macro nobody has", () => Run(excel, "Nobody"));
        excel.RunsMacroSheets = false;
        Refused<VbaException>("macro sheets turned off", () => Run(excel, "Go"));
        Is("a file that may have macros", "True", Workbook.Open(book.ToArray(WorkbookFormat.OpenXml)).Sheets.Any(s => s.Kind == SheetKind.Macro).ToString());
    }

    void Flow()
    {
        var (excel, _, macros, _) = Make("=SET.VALUE(C1,0)", "=FOR(\"i\",1,3)", "=FOR(\"j\",1,2)", "=IF(i=2)", "=GOTO(A8)", "=END.IF()", "=SET.VALUE(C1,C1+i*10+j)", "=NEXT()", "=NEXT()", "=WHILE(C1<200)", "=SET.VALUE(C1,C1+50)", "=NEXT()", "=RETURN(C1)");
        Is("loops within loops", "236", Run(excel, "Go").ToText());
        (excel, _, macros, _) = Make("=ARGUMENT(\"n\",1)", "=IF(n<=1,RETURN(1))", "=RETURN(n*Go(n-1))");
        Is("a macro that calls itself", "120", Run(excel, "Go", 5).ToText());
        (excel, _, macros, _) = Make("=IF(FALSE)", "=RETURN(1)", "=ELSE.IF(FALSE)", "=RETURN(2)", "=ELSE()", "=RETURN(3)", "=END.IF()");
        Is("ELSE", "3", Run(excel, "Go").ToText());
    }

    void Functions()
    {
        var (excel, book, macros, _) = Make("=RETURN(1)");
        Put(macros, 1, "Twice", "=ARGUMENT(\"num\",1)", "=RETURN(num*2)");
        book.Names["Twice"]!.MacroKind = MacroNameKind.Function;
        excel.EnableMacros(book);
        var sheet = book.Sheets[0];
        sheet["A1"] = 4;
        sheet.SetFormula("B1", "=Twice(A1)+1");
        book.Calculate();
        Is("a function of a macro sheet in a cell", "9", sheet["B1"].ToString());
        sheet["A1"] = 5;
        book.Calculate();
        Is("calculated anew with its argument", "11", sheet["B1"].ToString());
        sheet.Format("A1", new FormatChange { Fill = CellFill.Solid(StyleColor.FromRgb(0xFFFF00)) });
        book.Names.Set("Shade", "=GET.CELL(63,Data!$A$1)");
        sheet.SetFormula("C1", "=Shade");
        book.Names.Set("Tabs", "=GET.WORKBOOK(1)");
        sheet.SetFormula("C2", "=COUNTA(Tabs)");
        book.Calculate();
        Is("GET.CELL behind a name", "6", sheet["C1"].ToString());
        Is("GET.WORKBOOK behind a name", "2", sheet["C2"].ToString());
        book.Culture = Culture.DeDE;
        Is("the names a user knows", "=ZELLE.ZUORDNEN(63;Data!$A$1) =RÜCKSPRUNG(num*2)", $"{book.Names["Shade"]!.RefersToLocal(default)} {macros.FormulaLocal("B2")}");
        macros.SetFormulaLocal("D1", "=RÜCKSPRUNG(WAHR)");
        macros.Enter("D2", "wide=5");
        Is("what a user types", "=RETURN(TRUE) =SET.NAME(\"wide\",5)", $"{macros.Formula("D1")} {macros.Formula("D2")}");
        Refused<FormatException>("a command in a cell of another sheet", () => sheet.SetFormulaLocal("D1", "=SELECT(A1)"));
    }

    void Commands()
    {
        var (excel, book, macros, host) = Make("=SELECT(\"R2C2:R3C3\")", "=FORMULA(\"=1+1\",!D4)", "=FORMULA(\"text\")", "=FORMAT.FONT(\"Arial\",14,TRUE)", "=FORMAT.NUMBER(\"0.00\")", "=COLUMN.WIDTH(20,!B:B)", "=ROW.HEIGHT(30)", "=COPY(!B2,!F2)",
            "=DEFINE.NAME(\"Here\",\"=R2C2\")", "=ALERT(\"done\",2)", "=RETURN(INPUT(\"How many?\",1))");
        var sheet = book.Sheets[0];
        book.ActiveSheet = sheet;
        Is("commands", "5", Run(excel, "Go").ToText());
        Is("what they made", "2 text text Arial 14 True 0.00 20 30", $"{sheet["D4"]} {sheet["B2"]} {sheet["F2"]} {sheet.Style("B3").Font.Name} {sheet.Style("B3").Font.Size} {sheet.Style("C3").Font.Bold} {sheet.Style("C3").NumberFormatCode} {sheet.ColumnWidth(1)} {sheet.RowHeight(1)}");
        Is("the cells selected and the name", "B2:C3 Data!$B$2", $"{sheet.Selection[0]} {book.Names["Here"]!.Formula.TrimStart('=')}");
        Is("what was said", "done|How many?", string.Join('|', host.Said));
        (excel, book, macros, _) = Make("=WORKBOOK.INSERT(1)", "=WORKBOOK.NAME(GET.WORKBOOK(38),\"New\")", "=FORMULA(1)", "=WORKBOOK.SELECT(\"Data\")", "=RETURN(GET.WORKBOOK(4))");
        Is("sheets", "3 Data", $"{Run(excel, "Go").ToText()} {book.ActiveSheet.Name}");
        Is("the new one", "New 1", $"{book.Sheet("New")?.Name} {book.Sheet("New")?["A1"]}");
        (excel, book, macros, _) = Make("=ERROR(FALSE)", "=SELECT(\"nothing\")", "=RETURN(ISERROR(A2))");
        Is("a command that fails", "True", Run(excel, "Go").ToText());
        (excel, book, macros, _) = Make("=SELECT(\"nothing\")", "=RETURN(1)");
        Refused<VbaException>("one that ends the macro", () => Run(excel, "Go"));
        // Whoever has a button runs them as well, and macros of modules by ExecuteExcel4Macro.
        (excel, book, macros, _) = Make("=FORMULA(7,!A9)", "=RETURN(8)");
        book.ActiveSheet = book.Sheets[0];
        excel.EnableMacros(book);
        excel.ClickAsync(book, "Go", "Button 1").AsTask().GetAwaiter().GetResult();
        Is("a button", "7", book.Sheets[0]["A9"].ToString());
        Is("ExecuteExcel4Macro", "8 True", $"{excel.Object.Call("ExecuteExcel4Macro", "Macro1!Go()").ToText()} {excel.Object.Call("ExecuteExcel4Macro", "FORMULA(9,Data!R1C5)").ToText()}");
        Is("what it wrote", "9", book.Sheets[0]["E1"].ToString());
    }

    void Files()
    {
        foreach (var format in new[] { WorkbookFormat.OpenXml, WorkbookFormat.Binary, WorkbookFormat.Excel97 })
        {
            var (_, book, macros, _) = Make("=SET.VALUE(C1,2*3)", "=IF(C1>5)", "=SET.NAME(\"more\",10)", "=ELSE()", "=SET.NAME(\"more\",20)", "=END.IF()", "=FORMULA(more,!A1)", "=RETURN(C1+more)");
            var name = book.Names["Go"]!;
            (name.MacroKind, name.ShortcutKey) = (MacroNameKind.Command, 'k');
            var again = Workbook.Open(book.ToArray(format));
            again.ActiveSheet = again.Sheets[0];
            var excel = new ExcelApplication(new Host(default));
            excel.Open(again);
            Is($"{format}: the kind", "Macro Command k", $"{again.Sheets[1].Kind} {again.Names["Go"]!.MacroKind} {again.Names["Go"]!.ShortcutKey}");
            Is($"{format}: it runs", "16 10", $"{Run(excel, "Go").ToText()} {again.Sheets[0]["A1"]}");
        }
        // A cell that gives a name a value as Excel writes it, y=5 with a mark of its own.
        var (_, assigning, _, _) = Make("=SET.NAME(\"y\",C1+1)", "=RETURN(y*2)");
        var bytes = Part(assigning.ToArray(), "xl/macrosheets/sheet1.xml", t => t.Replace("<f>SET.NAME(\"y\",C1+1)", "<f bx=\"1\">y=C1+1"));
        var read = Workbook.Open(bytes);
        var runner = new ExcelApplication(new Host(default));
        runner.Open(read);
        Is("an assignment of a file", "2", Run(runner, "Go").ToText());
        Is("it is written as it was", true, Text(read.ToArray(), "xl/macrosheets/sheet1.xml").Contains(" bx=\"1\">y=C1+1<"));
        // All that is made here can be taken back.
        var undone = Workbook.Create("Data");
        undone.History.Begin();
        var sheet = undone.AddMacroSheet();
        undone.History.Begin();
        undone.Names.Set("Go", $"={sheet.Name}!$A$1");
        undone.Names["Go"]!.MacroKind = MacroNameKind.Function;
        undone.History.Undo();
        Is("a name taken back", "", undone.Names["Go"]?.Name ?? "");
        undone.History.Undo();
        Is("a macro sheet taken back", "1", undone.Sheets.Count.ToString());
        undone.History.Redo();
        undone.History.Redo();
        Is("and made again", "2 Function", $"{undone.Sheets.Count} {undone.Names["Go"]!.MacroKind}");
    }

    /// <summary>What reaches beyond the workbook is refused, and nothing runs that nobody allowed.</summary>
    void Reach()
    {
        foreach (var formula in new[] { "=CALL(\"kernel32\",\"Sleep\",\"JJ\",1)", "=REGISTER(\"kernel32\",\"Sleep\",\"JJ\")", "=FOPEN(\"C:\\x.txt\",3)", "=INITIATE(\"a\",\"b\")", "=EXEC(\"calc\")", "=SEND.KEYS(\"x\")", "=PRINT()", "=SEND.MAIL(\"a\")", "=RUN(\"C:\\Other.xls!Go\")" })
        {
            var (excel, _, macros, _) = Make(formula, "=RETURN(1)");
            Refused<VbaException>(formula, () => Run(excel, "Go"));
        }
        foreach (var (allows, runs, says) in new[] { (true, true, "opened"), (false, true, ""), (true, false, "") })
        {
            var (_, book, macros, _) = Make("=ALERT(\"opened\")", "=RETURN()");
            Put(macros, 1, "Auto_Open", "=ALERT(\"opened\")", "=RETURN()");
            var host = new Host(default) { Allows = allows };
            host.Disk.Add("C:\\Old.xlsm", book.ToArray(WorkbookFormat.OpenXml));
            var excel = new ExcelApplication(host) { RunsMacroSheets = runs };
            excel.OpenAsync("C:\\Old.xlsm").AsTask().GetAwaiter().GetResult();
            Is($"Auto_Open where macros are {allows} and macro sheets {runs}", says, string.Join('|', host.Said));
        }
    }

    void Limits()
    {
        var (excel, _, _, _) = Make("=GOTO(A1)");
        excel.MacroSheetStepLimit = 1000;
        Refused<OperationCanceledException>("a macro without an end", () => Run(excel, "Go"));
        (excel, _, _, _) = Make("=GOTO(A1)");
        using var stop = new CancellationTokenSource(50);
        Refused<OperationCanceledException>("one somebody stops", () => excel.RunAsync("Go", [], stop.Token).AsTask().GetAwaiter().GetResult());
        (excel, _, _, _) = Make("=Go()", "=RETURN(1)");
        Refused<VbaException>("one that calls itself without an end", () => Run(excel, "Go"));
        (excel, _, _, _) = Make("=FOR.CELL(\"one\",!A1:XFC1048576)", "=BREAK()", "=NEXT()", "=RETURN(5)");
        Is("very many cells", "5", Run(excel, "Go").ToText());
    }

    void Asked()
    {
        var book = Workbook.Create("Data");
        book.AddMacros().Add(VbaModuleKind.Standard, "M", """"
            Function Go() As String
                Dim s As Object
                Set s = ThisWorkbook.Sheets.Add(Type:=xlExcel4MacroSheet)
                s.Name = "Mac"
                s.Cells(1, 1).Formula = "=ERROR(FALSE)"
                s.Cells(2, 1).Formula = "=RETURN(5)"
                ThisWorkbook.Names.Add Name:="Begin", RefersTo:="=Mac!" & s.Cells(1, 1).Address, MacroType:=2
                Go = Application.Run("Begin")
                ThisWorkbook.Worksheets(1).Range("B2").Value = 1.5
                s.Range("D1").Formula = "=GET.CELL(5,'Data'!B2)"
                Go = Go & " " & s.Range("D1").Value & " " & s.Range("D1").Formula
                s.Range("D2").Formula = "=SELECT(!B2:C3)"
                Go = Go & " " & s.Range("D2").Value & " " & s.Range("D2").Formula
            End Function
            """");
        var excel = new ExcelApplication(new Host(new DateTime(2024, 5, 6)));
        excel.Open(book);
        excel.EnableMacros(book);
        Is("made and run by a macro of a module", "5 1.5 =GET.CELL(5,Data!B2) False =SELECT(!B2:C3)", Run(excel, "Go").ToText());
    }
}
