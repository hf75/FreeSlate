using System.Text;
using FreeSlate;
using FreeSlate.Vba;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Drawings;
using XlsxCheck.Vba;

namespace XlsxCheck.ActiveX;

// Controls put onto sheets, by programs and by macros, and copies of them.
public sealed partial class ActiveXSteps
{
    /// <summary>The controls a sheet can have.</summary>
    static readonly VbaControlKind[] kinds =
    [
        VbaControlKind.CommandButton, VbaControlKind.ComboBox, VbaControlKind.CheckBox, VbaControlKind.ListBox, VbaControlKind.TextBox, VbaControlKind.ScrollBar,
        VbaControlKind.SpinButton, VbaControlKind.OptionButton, VbaControlKind.Label, VbaControlKind.Image, VbaControlKind.ToggleButton,
    ];

    /// <summary>A workbook without macros that has each of them, one beneath the other.</summary>
    internal static Workbook All()
    {
        var book = Workbook.Create("Sheet1", "Other");
        book.Culture = Culture.EnUS;
        var sheet = book.Sheets[0];
        for (var i = 0; i < 5; i++)
            sheet[i, 7] = $"Entry {i + 1}";
        var top = 6.0;
        foreach (var kind in kinds)
        {
            var made = sheet.AddActiveX(kind, 60, top);
            top += made.Drawing.Height + 6;
        }
        SheetFormSteps.Control(sheet, "CheckBox1").LinkedCell = "J1";
        SheetFormSteps.Control(sheet, "CheckBox1").Value = true;
        SheetFormSteps.Control(sheet, "ComboBox1").InputRange = "H1:H5";
        SheetFormSteps.Control(sheet, "ComboBox1").Value = "Entry 2";
        SheetFormSteps.Control(sheet, "ListBox1").InputRange = "H1:H5";
        SheetFormSteps.Control(sheet, "TextBox1").Value = "Some text";
        SheetFormSteps.Control(sheet, "CommandButton1").Caption = "Go on";
        SheetFormSteps.Control(sheet, "ScrollBar1").LinkedCell = "J2";
        return book;
    }

    static string Lines(Worksheet sheet) => string.Join('|', sheet.Module!.Source().Split("\r\n").Where(l => l.StartsWith("Attribute VB_Control", StringComparison.Ordinal)).Select(l => l["Attribute VB_Control = ".Length..].Trim('"')));

    static int Parts(Workbook book) => book.Package.PartNames.Count(n => n.StartsWith("/xl/activeX/", StringComparison.OrdinalIgnoreCase) && !n.Contains("_rels", StringComparison.Ordinal));

    void Made()
    {
        using var book = All();
        var sheet = book.Sheets[0];
        Is("each is there", string.Join(' ', kinds.Select(k => $"{k}1:Forms.{k}.1")), string.Join(' ', Controls(sheet).Select(c => $"{c.Drawing.Name}:{c.ProgramId}")));
        Is("each with a picture", kinds.Length, Controls(sheet).Count(c => Kind(c.Drawing.Picture) == "metafile"));
        Is("with two parts each", 2 * kinds.Length, Parts(book));
        var (go, check) = (SheetFormSteps.Control(sheet, "CommandButton1"), SheetFormSteps.Control(sheet, "CheckBox1"));
        Is("moving with its cells, on whole pixels", (DrawingPlacement.Move, 60.0, 6.0, 72.0, 24.0), (go.Drawing.Placement, go.Drawing.Left, go.Drawing.Top, go.Drawing.Width, go.Drawing.Height));
        Is("in the font of the cells", ("Calibri", 11.25), (go.Control!.Font!.Name, go.Control.Font.Size));
        Is("with the colors of a window", (unchecked((int)0x80000005), unchecked((int)0x80000008), "Sheet1"), ((int)check["BackColor"]!, (int)check["ForeColor"]!, check["GroupName"]));
        Is("its cell has its value", "TRUE", sheet["J1"].ToString());
        Is("shown", (true, true), (Words(sheet).Contains("Go on", StringComparison.Ordinal), Words(sheet, printed: true).Contains("Entry 2", StringComparison.Ordinal)));
        var said = Said(sheet);
        foreach (var format in (WorkbookFormat[])[WorkbookFormat.OpenXml, WorkbookFormat.Binary, WorkbookFormat.Excel97])
        {
            using var read = Workbook.Open(book.ToArray(format));
            read.Culture = book.Culture;
            Alike($"saved as {format}", said, Said(read.Sheets[0]));
            Is($"each once in {format}", kinds.Length, read.Sheets[0].Drawings.Count);
            // The drawing of a binary workbook has frames for them (measured), which are hidden shapes again when something is changed.
            var isBinary = format == WorkbookFormat.Binary;
            Is($"what stands for them in {format}", isBinary ? (0, kinds.Length) : (kinds.Length, 0), Stood(read));
            SheetFormSteps.Control(read.Sheets[0], "Label1").Drawing.Left += 30;
            Is($"and when one was moved in {format}", (kinds.Length, 0), Stood(read));
            SheetFormSteps.Control(read.Sheets[0], "Label1").Drawing.Left -= 30;
            Is($"with their pictures in {format}", true, Controls(read.Sheets[0]).Zip(Controls(sheet)).All(p => p.First.Drawing.Picture!.AsSpan().SequenceEqual(p.Second.Drawing.Picture)));
        }
        Undoing(book, sheet);
        Copies(book, sheet);
        Refusals(book, sheet);
        Told();
        ByMacros();
    }

    /// <summary>The hidden shapes a drawing has for controls, and the frames.</summary>
    static (int Shapes, int Frames) Stood(Workbook book)
    {
        var drawing = Encoding.UTF8.GetString(book.Package.ReadBytes(book.Sheets[0].DrawingPart!));
        return (drawing.Split("<xdr:sp ").Length - 1, drawing.Split("compatSp ").Length - 1);
    }

    void Undoing(Workbook book, Worksheet sheet)
    {
        var (said, parts) = (Said(sheet), Parts(book));
        book.History.Begin("one more");
        var more = sheet.AddActiveX(VbaControlKind.CommandButton, 200, 40.4, 100, 30, "cmdMore");
        Is("a place between pixels", (199.5, 39.75), (more.Drawing.Left, more.Drawing.Top));
        Is("its caption is its name", ("cmdMore", "cmdMore"), (more.Caption, more.Drawing.Name));
        book.History.Undo();
        Is("undone", (said, parts), (Said(sheet), Parts(book)));
        book.History.Redo();
        Is("done again", ("cmdMore", parts + 2), (Controls(sheet)[^1].Drawing.Name, Parts(book)));
        book.History.Begin("rows");
        more = SheetFormSteps.Control(sheet, "cmdMore");
        var top = more.Drawing.Top;
        sheet.InsertRows(0, 2);
        Is("rows put in above it", top + 2 * sheet.RowHeight(0), SheetFormSteps.Control(sheet, "cmdMore").Drawing.Top);
        Is("and the cells it is bound to go along", ("J3", "H3:H7"), (SheetFormSteps.Control(sheet, "CheckBox1").LinkedCell.Replace("$", "", StringComparison.Ordinal), SheetFormSteps.Control(sheet, "ListBox1").InputRange.Replace("$", "", StringComparison.Ordinal)));
        book.History.Undo();
        book.History.Begin("gone");
        SheetFormSteps.Control(sheet, "cmdMore").Drawing.Delete();
        Is("deleted with its parts", (said, parts), (Said(sheet), Parts(book)));
        book.History.Undo();
        Is("and back", "cmdMore", Controls(sheet)[^1].Drawing.Name);
    }

    void Copies(Workbook book, Worksheet sheet)
    {
        var go = SheetFormSteps.Control(sheet, "CommandButton1");
        var copy = go.Drawing.CopyTo(sheet, 300, 100).ActiveX!;
        Is("a copy has a name of its own", ("CommandButton2", "Go on", 300.0), (copy.Drawing.Name, copy.Caption, copy.Drawing.Left));
        copy.Caption = "Another";
        Is("and parts of its own", ("Go on", "Another"), (SheetFormSteps.Control(sheet, "CommandButton1").Caption, SheetFormSteps.Control(sheet, "CommandButton2").Caption));
        copy = SheetFormSteps.Control(sheet, "cmdMore").Drawing.CopyTo(sheet, 300, 140).ActiveX!;
        Is("as one with a name somebody gave", "CommandButton3", copy.Drawing.Name);
        copy = go.Drawing.CopyTo(book.Sheets[1], 10, 10).ActiveX!;
        Is("on another sheet it keeps it", ("CommandButton1", "Go on"), (copy.Drawing.Name, copy.Caption));
        var whole = book.CopySheet(sheet, null);
        Is("with its sheet all do", string.Join(' ', Controls(sheet).Select(c => c.Drawing.Name + c.Caption)), string.Join(' ', Controls(whole).Select(c => c.Drawing.Name + c.Caption)));
        SheetFormSteps.Control(whole, "CommandButton1").Caption = "There";
        Is("and are controls of their own", "Go on", SheetFormSteps.Control(sheet, "CommandButton1").Caption);
        copy = SheetFormSteps.Control(sheet, "CommandButton2");
        copy.Drawing.Name = "cmdOther";
        Is("another name", ("cmdOther", 0), (SheetFormSteps.Control(sheet, "cmdOther").Drawing.Name, sheet.Sections.Sum(s => s.Markup?.Split("CommandButton2").Length - 1 ?? 0)));
        using var read = Workbook.Open(book.ToArray());
        read.Culture = book.Culture;
        Alike("the file has them all", string.Join('\n', book.Sheets.Select(Said)), string.Join('\n', read.Sheets.Select(Said)));
    }

    void Refusals(Workbook book, Worksheet sheet)
    {
        var said = Said(sheet);
        Refused<InvalidOperationException>("a name with a space", () => sheet.AddActiveX(VbaControlKind.Label, 0, 0, name: "My label"));
        Refused<InvalidOperationException>("a name that is there", () => sheet.AddActiveX(VbaControlKind.Label, 0, 0, name: "checkbox1"));
        Refused<ArgumentOutOfRangeException>("a frame", () => sheet.AddActiveX(VbaControlKind.Frame, 0, 0));
        Refused<ArgumentOutOfRangeException>("a place before the sheet", () => sheet.AddActiveX(VbaControlKind.Label, -1, 0));
        sheet.Protect();
        Refused<InvalidOperationException>("a protected sheet", () => sheet.AddActiveX(VbaControlKind.Label, 0, 0));
        sheet.Unprotect();
        Is("the sheet is as it was", said, Said(sheet));
    }

    /// <summary>The sheet's module has a line for each control.</summary>
    void Told()
    {
        using var book = Workbook.Create("Sheet1");
        book.AddMacros().Add(VbaModuleKind.Standard, "Module1");
        var sheet = book.Sheets[0];
        book.History.Begin("two");
        sheet.AddActiveX(VbaControlKind.CommandButton, 10, 10);
        sheet.AddActiveX(VbaControlKind.CheckBox, 10, 40, name: "chkFine");
        const string Two = "CommandButton1, 1, 0, MSForms, CommandButton|chkFine, 2, 1, MSForms, CheckBox";
        Is("the module tells of the controls", (Two, true), (Lines(sheet), book.Macros!.References.Any(r => r.Name == "MSForms")));
        using (var read = Workbook.Open(book.ToArray()))
            Is("in the file too", Two, Lines(read.Sheets[0]));
        book.History.Undo();
        Is("until it is undone", "", Lines(sheet));
        book.History.Redo();
        Is("and again", Two, Lines(sheet));
        SheetFormSteps.Control(sheet, "chkFine").Drawing.Name = "chkGood";
        SheetFormSteps.Control(sheet, "CommandButton1").Drawing.Delete();
        SheetFormSteps.Control(sheet, "chkGood").Drawing.CopyTo(sheet, 10, 80);
        Is("another name, one gone, a copy", "chkGood, 2, 1, MSForms, CheckBox|CheckBox1, 3, 2, MSForms, CheckBox", Lines(sheet));
    }

    /// <summary>Macros put controls onto sheets, copy them and take them off.</summary>
    void ByMacros()
    {
        const string Module = """
            Public Function Make() As String
                Dim b As Object, o As OLEObject, s As Shape
                Set o = ActiveSheet.OLEObjects.Add(ClassType:="Forms.CommandButton.1", Link:=False, DisplayAsIcon:=False, Left:=30, Top:=45, Width:=90, Height:=24)
                o.Name = "cmdGo"
                Set b = o.Object
                b.Caption = "Go"
                b.BackColor = vbGreen
                With ActiveSheet.OLEObjects.Add("Forms.CheckBox.1")
                    .LinkedCell = "C1"
                    .Object.Value = True
                    Make = .Name & " " & .TopLeftCell.Address & " " & .Width & "x" & .Height & " " & .progID
                End With
                Set s = ActiveSheet.Shapes.AddOLEObject(ClassType:="Forms.ListBox.1", Left:=30, Top:=90, Width:=60, Height:=60)
                s.OLEFormat.Object.Object.AddItem "One"
                Make = Make & "|" & s.Name & " " & s.Type & " " & ActiveSheet.OLEObjects.Count
            End Function
            Public Function Twice() As String
                Dim o As Object
                Set o = ActiveSheet.OLEObjects("cmdGo").Duplicate
                Twice = o.Name & " " & o.Object.Caption & " " & ActiveSheet.OLEObjects.Count
                o.Delete
                Twice = Twice & " " & ActiveSheet.OLEObjects.Count
            End Function
            Public Function Lacks() As String
                On Error Resume Next
                ActiveSheet.OLEObjects.Add "Word.Document.12"
                Lacks = (Err.Number <> 0) & " " & ActiveSheet.OLEObjects.Count
            End Function
            """;
        var workbook = new MacroWorkbook([("Module1", Module.ReplaceLineEndings("\n"))], new DateTime(2026, 12, 23, 12, 0, 0));
        var (book, sheet) = (workbook.Book, workbook.Book.Sheets[0]);
        workbook.Application.ActiveWorkbook = book;
        book.Macros![sheet.CodeName!]!.Code = "Private Sub cmdGo_Click()\r\n    Range(\"D1\").Value = cmdGo.Caption\r\nEnd Sub\r\n";
        sheet.Select(new RangeRef(1, 1, 1, 1));
        book.History.Begin("make");
        Is("made by a macro", "CheckBox1 $B$2 108x18 Forms.CheckBox.1|ListBox1 12 3", workbook.Run("Make"));
        var go = SheetFormSteps.Control(sheet, "cmdGo");
        Is("as it said", ("Go", 0x00FF00, 30.0, 45.0, 90.0, 24.0), (go.Caption, (int)go["BackColor"]!, go.Drawing.Left, go.Drawing.Top, go.Drawing.Width, go.Drawing.Height));
        Is("its picture too", (true, "TRUE"), (Words(sheet).Contains("Go", StringComparison.Ordinal), sheet["C1"].ToString()));
        var window = workbook.Application.ControlsOf(sheet)!;
        ShownDialogSteps.Click(window, 60, 55);
        Is("the module hears it", "Go", sheet["D1"].ToString());
        Is("twice", "CommandButton1 Go 4 3", workbook.Run("Twice"));
        Is("one of another program", "True 3", workbook.Run("Lacks").Replace("Wahr", "True", StringComparison.Ordinal));
        book.History.Undo();
        Is("all undone", 0, sheet.Drawings.Count);
    }
}
