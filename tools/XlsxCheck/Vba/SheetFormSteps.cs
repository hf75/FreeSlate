using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Vba;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Drawings;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;

namespace XlsxCheck.Vba;

/// <summary>
/// ActiveX controls on sheets while macros run: what macros see of them, the events the sheet's module hears, what the mouse and the keys do, their cells, what the file
/// keeps, and undoing. The Excel at hand starts no such controls: what is right follows Microsoft's documentation and what the same controls do in dialogs.
/// </summary>
public sealed class SheetFormSteps : SmallSteps
{
    public override string Name => "sheet-forms";

    const string Sheet = """
        Private Sub Go_Click()
            If Range("D9").Value = "ask" Then
                Ask.Show
                Range("D9").Value = "asked"
                Exit Sub
            End If
            Range("D1").Value = Range("D1").Value + 1
            Go.Caption = "Again"
            Word.Text = UCase$(Word.Text)
        End Sub
        Private Sub Word_Change()
            Range("D2").Value = Word.Text
        End Sub
        Private Sub Word_GotFocus()
            Range("D3").Value = "got"
        End Sub
        Private Sub Word_LostFocus()
            Range("D3").Value = "lost"
        End Sub
        Private Sub Word_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
            If KeyCode = vbKeyReturn Then Range("D5").Value = "Enter"
        End Sub
        Private Sub Yes_Click()
            Range("D4").Value = Me.Yes.Value
        End Sub
        Private Sub Choice_Change()
            Range("D6").Value = Choice.Text
        End Sub
        """;

    const string Module = """
        Option Explicit
        Public Function Names() As String
            Dim o As OLEObject
            For Each o In ActiveSheet.OLEObjects
                Names = Names & o.Name & " " & o.progID & " " & TypeName(o.Object) & " " & o.OLEType & "|"
            Next
        End Function
        Public Function Read() As String
            Read = Sheet1.Word.Text & "|" & Sheet1.Yes.Value & "|" & Sheet1.Choice.Value & "|" & Sheet1.Choice.ListCount & "|" & ActiveSheet.Go.Caption
        End Function
        Public Sub Give()
            Sheet1.Word.Text = "hello"
            ActiveSheet.OLEObjects("Yes").Object.Value = True
            ActiveSheet.Go.Caption = "Press"
            With Worksheets(1).OLEObjects("Go")
                .Left = 210
                .Object.BackColor = vbYellow
                .Object.Font.Bold = True
                .Object.Font.Size = 12
            End With
            Sheet1.Choice.ListIndex = 1
        End Sub
        Public Function Places() As String
            Dim c As Object
            Set c = Sheet1.OLEObjects("Word")
            Places = c.TopLeftCell.Address & " " & c.BottomRightCell.Address & " " & c.Left & " " & c.Width & " " & c.Visible & " " & c.Enabled & " " & c.Placement & " " & c.Index & " " & _
                Sheet1.OLEObjects.Count & " " & Sheet1.Yes.LinkedCell & " " & Sheet1.Choice.ListFillRange & " " & c.Parent.Name & " " & Sheet1.Word.Parent.Name
        End Function
        Public Function Lacks() As String
            On Error Resume Next
            Sheet1.OLEObjects("Nobody").Left = 1
            Lacks = Err.Number
            Err.Clear
            ActiveSheet.Nobody.Caption = ""
            Lacks = Lacks & " " & Err.Number
        End Function
        Public Function Kinds() As String
            Dim b As MSForms.CommandButton, c As Object, w As New Watcher
            Set b = Sheet1.Go
            b.Caption = "By its type"
            Sheet1.Word.Width = 120
            Sheet1.Choice.ListFillRange = ""
            Sheet1.Choice.List = Array("One", "Two")
            Sheet1.Choice.AddItem "Three"
            Set c = Sheet1.OLEObjects("Yes").Object
            Set w.Box = c
            c.Value = True
            Kinds = Sheet1.Go.Caption & " " & (TypeOf c Is MSForms.CheckBox) & " " & (TypeOf c Is MSForms.TextBox) & " " & Sheet1.Word.TopLeftCell.Row & " " & _
                Sheet1.OLEObjects("Word").Width & " " & Sheet1.Choice.ListCount & " " & w.Heard & " " & TypeName(Sheet1.Yes) & " " & Sheet1.Choice.LinkedCell & "."
        End Function
        Public Function Together() As String
            Dim o As OLEObject
            With Sheet1.OLEObjects
                .Enabled = False
                .Placement = xlFreeFloating
                .BringToFront
                Together = .Enabled & " " & .Placement & " " & Sheet1.Yes.Enabled
                .Enabled = True
            End With
            For Each o In Sheet1.OLEObjects
                Together = Together & " " & o.Name
            Next
        End Function
        Public Sub Pressed(Optional ByVal times As Long = 1)
            Range("D7").Value = "pressed " & times
        End Sub
        Public Sub Clear()
            Range("F1").Value = False
        End Sub
        """;

    public override void Run(string folder)
    {
        Told();
        Worked(folder);
        Bound();
        Asking();
        Together();
        Assigned();
    }

    /// <summary>A workbook with four controls on its sheet and the procedures that hear them.</summary>
    internal static MacroWorkbook Make()
    {
        var workbook = new MacroWorkbook([("Module1", Module.ReplaceLineEndings("\n"))], new DateTime(2026, 12, 23, 12, 0, 0));
        var book = workbook.Book;
        var sheet = book.Sheets[0];
        sheet["H1"] = "Red";
        sheet["H2"] = "Green";
        sheet["H3"] = "Blue";
        book.Macros![sheet.CodeName!]!.Code = Sheet.ReplaceLineEndings("\r\n");
        book.Macros.Add(VbaModuleKind.Class, "Watcher", "Public WithEvents Box As MSForms.CheckBox\r\nPublic Heard As Long\r\nPrivate Sub Box_Click()\r\n    Heard = Heard + 1\r\nEnd Sub\r\n");
        var ask = book.Macros.Add(VbaModuleKind.Form, "Ask", "Private Sub Fine_Click()\r\n    Range(\"D8\").Value = Answer.Text\r\n    Unload Me\r\nEnd Sub\r\n").Form!;
        ask.Add(VbaControlKind.TextBox, "Answer");
        ask.Add(VbaControlKind.CommandButton, "Fine")["Default"] = true;
        var form = book.Macros.Add(VbaModuleKind.Form, "Scratch").Form!;
        var number = 0;
        Put(VbaControlKind.CommandButton, "Go", (6, 6, 72, 24), "", c => c["Caption"] = "Go");
        Put(VbaControlKind.TextBox, "Word", (6, 40, 90, 18), "", _ => { });
        Put(VbaControlKind.CheckBox, "Yes", (6, 64, 90, 18), " linkedCell=\"F1\"", c => c["Caption"] = "Yes");
        Put(VbaControlKind.ComboBox, "Choice", (6, 88, 90, 18), " listFillRange=\"H1:H3\"", _ => { });
        book.Macros.Remove(book.Macros["Scratch"]!);
        workbook.Application.ActiveWorkbook = book;
        return workbook;

        void Put(VbaControlKind kind, string name, (double X, double Y, double W, double H) at, string says, Action<VbaControl> design)
        {
            var control = form.Add(kind, name);
            design(control);
            Embed(sheet, 1025 + number++, control, name, at, says);
        }
    }

    static readonly Dictionary<VbaControlKind, string> Classes = new()
    {
        [VbaControlKind.CommandButton] = "{D7053240-CE69-11CD-A777-00DD01143C57}", [VbaControlKind.TextBox] = "{8BD21D10-EC42-11CE-9E0D-00AA006002F3}",
        [VbaControlKind.CheckBox] = "{8BD21D40-EC42-11CE-9E0D-00AA006002F3}", [VbaControlKind.ComboBox] = "{8BD21D30-EC42-11CE-9E0D-00AA006002F3}",
    };

    /// <summary>Puts a control on a sheet as Excel writes one.</summary>
    static void Embed(Worksheet sheet, int id, VbaControl control, string name, (double X, double Y, double W, double H) at, string says)
    {
        const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", Ax = "http://schemas.microsoft.com/office/2006/activeX";
        LegacyDrawing.Make(sheet);
        var root = XElement.Parse($"<ax:ocx ax:classid=\"{Classes[control.Kind]}\" ax:persistence=\"persistPropertyBag\" xmlns:ax=\"{Ax}\" xmlns:r=\"{Relationships}\"/>");
        control.ToPart(root, _ => null, _ => "");
        var link = SheetParts.Add(sheet.Workbook.Package, sheet.Part!, $"/xl/activeX/activeX{id - 1024}.xml", Encoding.UTF8.GetBytes(root.ToString()), Relationships + "/control", "application/vnd.ms-office.activeX+xml");
        var legacy = LegacyDrawing.Of(sheet)!;
        FormattableString style = $"position:absolute;margin-left:{at.X}pt;margin-top:{at.Y}pt;width:{at.W}pt;height:{at.H}pt;z-index:{id - 1024}";
        legacy.Add($"<v:shape id=\"{name}\" o:spid=\"_x0000_s{id}\" type=\"#_x0000_t201\" style='{FormattableString.Invariant(style)}' stroked=\"f\" o:insetmode=\"auto\"><x:ClientData ObjectType=\"Pict\"><x:SizeWithCells/><x:Anchor>0, 0, 0, 0, 1, 0, 1, 0</x:Anchor><x:CF>Pict</x:CF></x:ClientData></v:shape>", ControlMarkup.LegacyType, ControlMarkup.LegacyTypeMarkup);
        legacy.Write();
        ControlMarkup.Enter(sheet, "controls", XElement.Parse($"<control xmlns=\"{sheet.MainNamespace}\" xmlns:r=\"{Relationships}\" shapeId=\"{id}\" r:id=\"{link}\" name=\"{name}\"><controlPr defaultSize=\"0\"{says}><anchor moveWithCells=\"1\"><from/><to/></anchor></controlPr></control>"));
        var drawing = sheet.Drawings.First(d => d.ActiveX != null && d.Name == name);
        (drawing.Left, drawing.Top, drawing.Width, drawing.Height) = at;
    }

    /// <summary>What macros see of the controls, and give them.</summary>
    void Told()
    {
        var workbook = Make();
        Is("the controls of a sheet", "Go Forms.CommandButton.1 CommandButton 2|Word Forms.TextBox.1 TextBox 2|Yes Forms.CheckBox.1 CheckBox 2|Choice Forms.ComboBox.1 ComboBox 2|", workbook.Run("Names"));
        Is("what they hold", "|||3|Go", workbook.Run("Read"));
        Is("where they are", "$A$3 $B$4 6 90 Wahr Wahr 2 2 4 F1 H1:H3 Sheet1 Sheet1", workbook.Run("Places"));
        Is("what is not there", "1004 438", workbook.Run("Lacks"));
        Is("their kinds", "By its type Wahr Falsch 3 120 3 1 CheckBox .", Make().Run("Kinds"));
        workbook.Book.History.Begin("Give");
        workbook.Run("Give");
        Is("given by a macro", "hello|Wahr|Green|3|Press", workbook.Run("Read"));
        var sheet = workbook.Book.Sheets[0];
        Is("its events are heard", "hello|TRUE|Green|TRUE", $"{sheet["D2"]}|{sheet["D4"]}|{sheet["D6"]}|{sheet["F1"]}");
        var go = sheet.Drawings.First(d => d.Name == "Go");
        Is("and the file has it", ("Press", 0xFFFF, 210.0, "hello", true), (go.ActiveX!.Caption, (int)go.ActiveX["BackColor"]!, go.Left, (string?)Control(sheet, "Word").Value, (bool?)Control(sheet, "Yes").Value));
        Is("with its font", (true, 12.0), (go.ActiveX.Control!.Font!.Bold, go.ActiveX.Control.Font.Size));
        workbook.Book.History.Undo();
        Is("until it is undone", ("|||", "|||3|Go"), ($"{sheet["D2"]}|{sheet["D4"]}|{sheet["D6"]}|{sheet["F1"]}", workbook.Run("Read")));
    }

    internal static ActiveXControl Control(Worksheet sheet, string name) => sheet.Drawings.First(d => d.Name == name).ActiveX!;

    /// <summary>The user works them.</summary>
    void Worked(string folder)
    {
        var workbook = Make();
        var sheet = workbook.Book.Sheets[0];
        var window = workbook.Application.ControlsOf(sheet)!;
        Is("they are drawn", true, ShownDialogSteps.Texts(window.Render()).Contains("Go", StringComparison.Ordinal));
        Is("whose the mouse is", (true, false), (window.IsOver(20, 48), window.IsOver(150, 48)));
        ShownDialogSteps.Click(window, 20, 48);
        ShownDialogSteps.Type(window, "abc");
        Is("typed into a box", ("abc|got", "Word"), ($"{sheet["D2"]}|{sheet["D3"]}", window.Focus));
        ShownDialogSteps.Key(window, 13);
        ShownDialogSteps.Wait(window.LeaveAsync());
        Is("Enter, and back to the cells", ("Enter|lost", ""), ($"{sheet["D5"]}|{sheet["D3"]}", window.Focus));
        workbook.Book.History.Begin("Click");
        ShownDialogSteps.Click(window, 20, 18);
        Is("a click on the button", "1|ABC|Again", $"{sheet["D1"]}|{sheet["D2"]}|{Control(sheet, "Go").Caption}");
        ShownDialogSteps.Click(window, 14, 73);
        Is("a click on the check box", "TRUE|TRUE", $"{sheet["D4"]}|{sheet["F1"]}");
        using (var saved = Workbook.Open(workbook.Book.ToArray()))
            Is("is saved", ("Again", "ABC", true), (Control(saved.Sheets[0], "Go").Caption, (string?)Control(saved.Sheets[0], "Word").Value, (bool?)Control(saved.Sheets[0], "Yes").Value));
        workbook.Book.History.Undo();
        Is("and undone", ("|abc|", "abc|||3|Go"), ($"{sheet["D1"]}|{sheet["D2"]}|{sheet["D4"]}", workbook.Run("Read")));
    }

    /// <summary>What a cell and a control are to each other.</summary>
    void Bound()
    {
        var workbook = Make();
        var sheet = workbook.Book.Sheets[0];
        workbook.Run("Give");
        workbook.Run("Clear");
        Is("the cell turns the box off", "hello|Falsch|Green|3|Press", workbook.Run("Read"));
        Is("and it says so", "FALSE", sheet["D4"].ToString());
    }

    /// <summary>A button that opens a dialog, which has to be answered before the sheet goes on.</summary>
    void Asking()
    {
        var workbook = Make();
        var sheet = workbook.Book.Sheets[0];
        sheet["D9"] = "ask";
        var window = workbook.Application.ControlsOf(sheet)!;
        ShownDialogSteps.Wait(window.PressAsync(20, 18));
        var click = window.ReleaseAsync(20, 18).AsTask();
        var dialog = workbook.Surroundings.Hands.Windows[^1];
        Is("a button opens a dialog and waits for it", ("Ask", true, false), (dialog.Name, dialog.IsModal, click.IsCompleted));
        ShownDialogSteps.Click(window, 14, 73);
        Is("the sheet's controls wait too", "", sheet["D4"].ToString());
        ShownDialogSteps.Type(dialog, "yes");
        ShownDialogSteps.Key(dialog, 13);
        ShownDialogSteps.Wait(new(click));
        Is("until it is answered", ("yes|asked", false), ($"{sheet["D8"]}|{sheet["D9"]}", dialog.IsOpen));
    }

    /// <summary>A form control, which is no ActiveX control, runs the macro it is assigned to.</summary>
    void Assigned()
    {
        var workbook = Make();
        var sheet = workbook.Book.Sheets[0];
        var button = sheet.AddControl(ControlKind.Button, 150, 60, 60, 24).Drawing;
        (button.Name, button.Macro) = ("Start", "Module1.Pressed");
        var window = new SheetWindow(sheet, 1000, 600);
        var first = window.Bounds(new RangeRef(0, 0, 0, 0))!.Value;
        var (left, top) = (first.X + 240, first.Y + 96);
        window.Press(left, top);
        var clicked = window.Release(left, top)!;
        ShownDialogSteps.Wait(workbook.Application.ClickAsync(workbook.Book, clicked.Macro, clicked.Name));
        Is("a form control calls its macro", "pressed 1", sheet["D7"].ToString());
        button.Macro = "'Pressed 3'";
        ShownDialogSteps.Wait(workbook.Application.ClickAsync(workbook.Book, button.Macro, button.Name));
        Is("with what the call says", "pressed 3", sheet["D7"].ToString());
    }

    /// <summary>All the controls of a sheet at once.</summary>
    void Together()
    {
        var workbook = Make();
        var names = string.Join(' ', workbook.Book.Sheets[0].Drawings.Where(d => d.ActiveX != null).Select(d => d.Name));
        Is("all of them at once", "Falsch 3 Falsch " + names, workbook.Run("Together"));
    }
}
