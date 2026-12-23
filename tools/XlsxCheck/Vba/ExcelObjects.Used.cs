using FreeSlate;
using FreeSlate.Vba;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Vba;

namespace XlsxCheck.Vba;

// What a program does with macros: opens workbooks that have some, tells of what its user does, takes back what they did.
public sealed partial class ExcelObjects
{
    sealed class Host : IExcelHost
    {
        public bool Allows;
        public string Printed = "";
        public VbaMessageButton? Answer;

        public VbaFiles? Files { get; } = new VbaMemoryFiles();

        public DateTime Now { get; set; } = new(2026, 1, 2, 10, 0, 0);

        public void Print(string text, bool endsLine) => Printed += text + (endsLine ? ";" : "");

        public bool AllowsMacros(Workbook book, string path) => Allows;

        public ValueTask<VbaMessageButton> Confirm(VbaMessage message) => new(Answer ?? message.Default);

        /// <summary>What was printed since the last time.</summary>
        public string Said()
        {
            var said = Printed;
            Printed = "";
            return said;
        }
    }

    static T Wait<T>(ValueTask<T> task) => task.AsTask().GetAwaiter().GetResult();

    static void Wait(ValueTask task) => task.AsTask().GetAwaiter().GetResult();

    /// <summary>A workbook with code behind it and its sheet, and a module.</summary>
    static Workbook Book(string behind, string sheet, string module)
    {
        var book = Workbook.Create();
        var project = book.AddMacros();
        project.Modules.First(m => m.Kind == VbaModuleKind.Document && m.Name == (book.CodeName ?? "ThisWorkbook")).Code = behind;
        project.Modules.First(m => m.Kind == VbaModuleKind.Document && m.Name != (book.CodeName ?? "ThisWorkbook")).Code = sheet;
        project.Add(VbaModuleKind.Standard, "Module1", module);
        return book;
    }

    const string Behind = """
        Private Sub Workbook_Open()
            Debug.Print "open"
        End Sub
        Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)
            Debug.Print "before save"
            Cancel = Range("A1").Value = "no"
        End Sub
        Private Sub Workbook_BeforeClose(Cancel As Boolean)
            Debug.Print "before close"
            Cancel = Range("A1").Value = "no"
        End Sub
        """;

    const string Sheet = """
        Private Sub Worksheet_Change(ByVal Target As Range)
            Debug.Print "change " & Target.Address(0, 0)
            If Target.Column <> 2 Then Exit Sub
            Application.EnableEvents = False
            Target.Offset(0, 1).Value = UCase(Target.Value)
            Application.EnableEvents = True
        End Sub
        Private Sub Worksheet_SelectionChange(ByVal Target As Range)
            Debug.Print "select " & Target.Address(0, 0)
        End Sub
        Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
            Cancel = Target.Row = 1
        End Sub
        """;

    const string Module = """
        Public Sub Auto_Open()
            Debug.Print "auto open"
        End Sub
        Public Sub Clear()
            Cells.ClearContents
            Range("A1").Value = "cleared"
        End Sub
        Public Function Tax(ByVal amount As Double, Optional ByVal rate As Double = 0.19) As Double
            Tax = amount * rate
        End Function
        Public Function Many(ByVal cells As Range) As Variant
            Many = Array(cells.Count, cells.Cells(1).Value, CVErr(xlErrNA))
        End Function
        Public Function Sly() As Double
            Range("Z1").Value = 1
            Sly = 2
        End Function
        Private Sub Hidden()
        End Sub
        """;

    void Used()
    {
        var host = new Host();
        var excel = new ExcelApplication(host);
        var file = Book(Behind, Sheet, Module).ToArray();
        host.Files!.CreateFolder(@"C:\Data");
        using (var stream = host.Files.Open(@"C:\Data\Own.xlsm", FileMode.Create, FileAccess.Write))
            stream.Write(file);

        // Nothing runs where nobody said that it may.
        var book = Wait(excel.OpenAsync(@"C:\Data\Own.xlsm"));
        Is("opened by a program that lets no macro run", "", host.Said());
        var sheet = book.Sheets[0];
        Wait(excel.EnterAsync(sheet, new CellRef(0, 0), "1"));
        Is("an entry there", "", host.Said());
        sheet["D1"] = CellValue.From(100);
        sheet.SetFormula(0, 4, "Tax(D1)");
        book.Calculate();
        Is("a function of macros that may not run gives nothing", 0.0, sheet["E1"].Number);

        excel.EnableMacros(book);
        book.Calculate();
        Is("let run, it calculates", 19.0, sheet["E1"].Number);
        excel.Close(book);

        host.Allows = true;
        book = Wait(excel.OpenAsync(@"C:\Data\Own.xlsm"));
        sheet = book.Sheets[0];
        Is("opened by one that lets them", "open;auto open;", host.Said());
        Wait(excel.EnterAsync(sheet, new CellRef(1, 1), "word"));
        Is("an entry tells of itself", "change B2;", host.Said());
        Is("and is answered", "WORD", sheet["C2"].Text);
        sheet["B3"] = CellValue.From("quiet");
        Is("what the program does tells nothing", "", host.Said());
        Wait(excel.SelectAsync(sheet, new RangeRef(3, 1, 4, 2)));
        Is("cells selected", "select B4:C5;", host.Said());
        Is("a double click a macro takes for its own", true, Wait(excel.DoubleClickAsync(sheet, new CellRef(0, 0))));
        Is("one it leaves to the program", false, Wait(excel.DoubleClickAsync(sheet, new CellRef(5, 0))));

        host.Said();
        sheet["A1"] = CellValue.From("no");
        Is("a macro keeps the workbook from being saved", false, Wait(excel.SaveAsync(book)));
        Is("and from being closed", false, Wait(excel.CloseAsync(book, false)));
        sheet["A1"] = CellValue.From("yes");
        Is("or not", true, Wait(excel.SaveAsync(book)));
        Is("told before each", "before save;before close;before save;", host.Said());

        Is("the list of macros", "Clear", string.Join(", ", excel.Macros.Select(m => m.Name).Where(n => !n.StartsWith("Auto", StringComparison.Ordinal))));

        book.History.Begin("typed");
        sheet["A9"] = CellValue.From(9);
        Wait(excel.RunAsync("Clear"));
        Is("a macro cleared the sheet", "cleared", sheet["A1"].Text + sheet["A9"].Text);
        book.History.Undo();
        Is("what it did is taken back in one step", 9.0, sheet["A9"].Number);
        Is("not what was done before", "yes", sheet["A1"].Text);

        // What Excel asks its user, a program answers.
        Wait(excel.EnterAsync(sheet, new CellRef(10, 0), "changed"));
        host.Answer = VbaMessageButton.Cancel;
        Is("closing is given up where the user cancels", false, Wait(excel.CloseAsync(book)));
        host.Answer = VbaMessageButton.No;
        Is("or done without saving", true, Wait(excel.CloseAsync(book)));
        Is("then it is not open any more", 0, excel.Workbooks.Count);

        Refused<VbaException>("a member that is not done names itself", () => excel.AsObject.Call("SensitivityLabelPolicy"));
    }

    void InFormulas()
    {
        var host = new Host();
        var excel = new ExcelApplication(host);
        var book = Book("", "", Module);
        excel.Open(book);
        excel.EnableMacros(book);
        var sheet = book.Sheets[0];
        sheet["A1"] = CellValue.From(200);
        sheet.SetFormula(0, 1, "Tax(A1)");
        sheet.SetFormula(0, 2, "Tax(A1,0.5)");
        Wait(excel.CalculateAsync());
        Is("functions of a module calculate", "38 100", $"{sheet["B1"].Number} {sheet["C1"].Number}");
        sheet["A1"] = CellValue.From(300);
        Wait(excel.CalculateAsync());
        Is("again when what they read changes", 57.0, sheet["B1"].Number);
        book.Macros!["Module1"]!.Code = Module.Replace("amount * rate", "amount * rate + 1", StringComparison.Ordinal);
        Wait(excel.CalculateAsync());
        Is("and when the code does", 58.0, sheet["B1"].Number);
        sheet.SetFormula(1, 0, "Tax(\"x\")");
        sheet.SetFormula(2, 0, "INDEX(Many(A1:B2),1,1)");
        sheet.SetFormula(2, 1, "INDEX(Many(A1:B2),1,3)");
        sheet.SetFormula(3, 0, "Sly()");
        sheet.SetFormula(4, 0, "Tax(A5)");
        Wait(excel.CalculateAsync());
        Is("a text for a number", CellError.Value, sheet["A2"].Error);
        Is("an array of a number, a value and an error", $"4 {CellError.NotAvailable}", $"{sheet["A3"].Number} {sheet["B3"].Error}");
        Is("a function that changes a cell", CellError.Value, sheet["A4"].Error);
        Is("changes none", true, sheet["Z1"].IsEmpty);
        Is("one that goes round in a circle", 0.0, sheet["A5"].Number);
        var again = Workbook.Open(book.ToArray());
        Is("the file keeps the formula and its value", "=Tax(A1) 58", again.Sheets[0].Formula(0, 1) + " " + again.Sheets[0]["B1"].Number);
    }

    /// <summary>Cells named with their sheet, and who called a macro.</summary>
    void Named()
    {
        var host = new Host();
        var excel = new ExcelApplication(host);
        var book = Book("", "", """
            Public Function Where(ByVal name As String) As String
                On Error Resume Next
                Where = Range(name).Parent.Name & " " & Range(name).Address(0, 0)
                If Err.Number <> 0 Then Where = "error " & Err.Number
            End Function
            Public Function OnSecond(ByVal name As String) As String
                On Error Resume Next
                OnSecond = Sheets(2).Range(name).Address(0, 0)
                If Err.Number <> 0 Then OnSecond = "error " & Err.Number
            End Function
            Public Function Who() As String
                If TypeName(Application.Caller) = "Range" Then Who = Application.Caller.Address(0, 0) Else Who = TypeName(Application.Caller) & " " & CStr(Application.Caller)
            End Function
            Public Sub Clicked()
                Debug.Print Who()
            End Sub
            """);
        excel.Open(book);
        excel.EnableMacros(book);
        var sheet = book.Sheets[0];
        book.AddSheet("My data");
        string Said(string function, string name) => Wait(excel.RunAsync(function, [name])).ToText();
        Is("cells of another sheet", "My data B2:C3", Said("Where", "'My data'!B2:C3"));
        Is("of the active one, with its name", $"{sheet.Name} B2", Said("Where", $"{sheet.Name}!B2"));
        Is("of a sheet that is not there", "error 1004", Said("Where", "Nowhere!B2"));
        Is("a sheet has no cells of another", "error 1004", Said("OnSecond", $"{sheet.Name}!B2"));
        sheet.SetFormula(4, 3, "Who()");
        Wait(excel.CalculateAsync());
        Is("a formula calls from its cell", "D5", sheet["D5"].Text);
        Wait(excel.RunAsync("Clicked"));
        Wait(excel.ClickAsync(book, "Clicked", "Button 1"));
        Is("the user from nowhere, a click from its object", "Error Error 2023;String Button 1;", host.Said());
    }

    /// <summary>Sheets that go to another workbook, with what names cells on them.</summary>
    void Elsewhere()
    {
        static byte[] Picture(double first) => Make.DrawingsExcel.Picture((int)first + 3, 3, 96);
        Workbook Charted(string name, double first)
        {
            var book = Workbook.Create();
            var sheet = book.Sheets[0];
            sheet.Name = name;
            for (var i = 0; i < 4; i++)
                (sheet[i, 0], sheet[i, 1]) = ("p" + i, first + i);
            sheet.SetDynamicFormula(0, 6, "SORT(B1:B4,,-1)");
            sheet["I1"] = CellError.Blocked;
            sheet.InsertPictureInCell("K1", Picture(first), name + "'s");
            sheet.AddChart(ChartKind.Waterfall, "A1:B4", "D2:J15");
            sheet.AddControl(ControlKind.CheckBox, 700, 20, 90, 20).LinkedCell = "$A$9";
            return book;
        }
        var (one, two) = (Charted("One", 1), Charted("Two", 11));
        var taken = one.TakeSheets([two.Sheets[0]], after: one.Sheets[0])[0];
        Is("the chart of a sheet taken over names its cells", "Two!$B$1:$B$4 11", $"{taken.Charts.First().Series[0].Values} {taken["B1"].Number}");
        Is("that of the sheet there stays", "One!$B$1:$B$4", one.Sheets[0].Charts.First().Series[0].Values);
        var read = Workbook.Open(one.ToArray());
        Is("in the file too", "One!$B$1:$B$4 Two!$B$1:$B$4", string.Join(" ", read.Sheets.Select(s => s.Charts.First().Series[0].Values)));
        read.Calculate();
        Is("with arrays that spill and newer errors", "4 14 Blocked Blocked", $"{read.Sheets[0]["G1"].Number} {read.Sheets[1]["G1"].Number} {read.Sheets[0]["I1"].Error} {read.Sheets[1]["I1"].Error}");
        Is("and pictures in cells", "One's True, Two's True", string.Join(", ", read.Sheets.Select(s => $"{s["K1"].Rich?.Picture?.Description} {s["K1"].Rich?.Picture?.Data.AsSpan().SequenceEqual(Picture(s["B1"].Number))}")));
        Is("over four cells", "1 11", $"{read.Sheets[0]["G4"].Number} {read.Sheets[1]["G4"].Number}");
        Is("and their controls", "$A$9 $A$9", string.Join(" ", read.Sheets.Select(s => s.Controls[0].LinkedCell)));
        var both = one.CopySheetsToNew([.. one.Sheets]);
        Is("two in a workbook of their own", "One!$B$1:$B$4 Two!$B$1:$B$4", string.Join(" ", both.Sheets.Select(s => s.Charts.First().Series[0].Values)));
    }

    void Parts()
    {
        var book = Workbook.Create();
        var sheet = book.Sheets[0];
        var free = sheet.EditableRanges.Add("Input", "B2:C3");
        var locked = sheet.EditableRanges.Add("Prices", "E1:E9", "key");
        Refused<InvalidOperationException>("a title that is in use", () => sheet.EditableRanges.Add("input", "A1"));
        sheet.Protect(null);
        Is("cells users may change on a protected sheet", "True False False", $"{sheet.CanEdit(1, 1)} {sheet.CanEdit(0, 0)} {sheet.CanEdit(0, 4)}");
        Refused<FreeSlate.Opc.PasswordException>("a wrong password", () => locked.Unlock("no"));
        locked.Unlock("key");
        Is("the right one", true, sheet.CanEdit(0, 4));
        Refused<InvalidOperationException>("they stay as they are while the sheet is protected", free.Delete);
        sheet.Unprotect(null);
        sheet.Protect(null);
        Is("a sheet protected anew asks again", false, sheet.CanEdit(0, 4));
        sheet.Unprotect(null);
        sheet.InsertRows(0, 1);
        Is("they move with their cells", "B3:C4", free.Ranges[0].ToMarkup());
        var read = Workbook.Open(book.ToArray()).Sheets[0].EditableRanges;
        Is("read again", "Input B3:C4 False, Prices E2:E10 True", string.Join(", ", read.Select(r => $"{r.Title} {r.Ranges[0].ToMarkup()} {r.HasPassword}")));
        book.History.Begin("delete");
        free.Delete();
        Is("one deleted", 1, sheet.EditableRanges.Count);
        book.History.Undo();
        Is("and back", "Input", sheet.EditableRanges[0].Title);
    }
}
