using FreeSlate;
using FreeSlate.Vba;
using FreeSlate.Vba.Dialogs;
using FreeSlate.Xlsx;

namespace XlsxCheck.Vba;

/// <summary>
/// Macros that write macros: the project, its modules, their lines, dialogs and references as objects (VBProject, VBE). Excel gives these objects only where the user trusts such access, which is not set on the machine that
/// was asked; so what stands here follows Microsoft's documentation, and how Excel refuses is in questions/vba/macrorest.
/// </summary>
public sealed class ProjectSteps : SmallSteps
{
    public override string Name => "vba-project";

    public override void Run(string folder)
    {
        foreach (var steps in new[] { Refusals, Lines, Components, Running, Handlers, Files, Dialogs, References, Kept })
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

    /// <summary>A workbook whose macros may work on macros, with one module.</summary>
    static (Workbook Book, ExcelApplication Excel, MacroWorkbook.Host Host) New(string code, bool trusts = true)
    {
        var host = new MacroWorkbook.Host(new DateTime(2024, 3, 15));
        host.Disk.CreateFolder(@"C:\Work");
        var excel = new ExcelApplication(host) { TrustsProjects = trusts };
        var book = Workbook.Create();
        book.AddMacros().Add(VbaModuleKind.Standard, "Module1", code);
        book.Macros!.AddReference(VbaReference.To("MSForms", new("0D452EE1-E08F-101A-852E-02608C4D0BB4"), 2, 0));
        book.FileName = @"C:\Work\Book.xlsm";
        excel.Open(book);
        excel.EnableMacros(book);
        return (book, excel, host);
    }

    static VbaValue Run(ExcelApplication excel, string macro) => excel.RunAsync(macro).AsTask().GetAwaiter().GetResult();

    void Gives(string what, string wanted, string code, string more = "", Action<Workbook, MacroWorkbook.Host>? after = null)
    {
        var (book, excel, host) = New("Function Test()\nOn Error GoTo Failed\n" + code + "\nExit Function\nFailed:\nTest = Test & \"!\" & Err.Number\nEnd Function\n" + more);
        string got;
        try
        {
            got = Run(excel, "Test").ToText();
        }
        catch (VbaException e)
        {
            got = e.Number + " " + e.Message;
        }
        Is(what, wanted, got);
        after?.Invoke(book, host);
    }

    void Refusals()
    {
        var (locked, looking, _) = New("Function Test()\nDim b\nOn Error Resume Next\nWith Workbooks(1).VBProject\nTest = .Protection & \" \" & .Name\nTest = Test & \" \" & .VBComponents.Count\nTest = Test & Err.Number\nEnd With\nEnd Function");
        locked.Macros!.Protect("secret");
        Is("a project that is locked", "1 VBAProject50289", Run(looking, "Test").ToText().Replace(" 50289", "50289", StringComparison.Ordinal));
        var (_, excel, _) = New(""""
            Function Test()
            On Error Resume Next
            Dim n
            n = ThisWorkbook.VBProject.Name
            Test = Err.Number & "|"
            Err.Clear
            n = Application.VBE.Version
            Test = Test & Err.Number & "|" & ThisWorkbook.HasVBProject
            End Function
            """", trusts: false);
        Is("nobody trusts access to projects at first", "1004|1004|True", Run(excel, "Test").ToText());
    }

    void Lines()
    {
        const string Begin = "Dim m: Set m = ThisWorkbook.VBProject.VBComponents.Add(1).CodeModule\nm.DeleteLines 1, 0\n";
        const string Fresh = "Dim m: Set m = ThisWorkbook.VBProject.VBComponents.Add(1).CodeModule\n";
        Gives("a new module is empty", "Module2|0|0", Fresh + "Test = m.Name & \"|\" & m.CountOfLines & \"|\" & m.CountOfDeclarationLines");
        Gives("no lines to take away is an error", "!5", Begin);
        Gives("lines from a text", "4|Sub a()|    x = 1|End Sub", Fresh + "m.AddFromString \"Option Explicit\" & vbCrLf & \"sub a()\" & vbCrLf & \"    x=1\" & vbCrLf & \"end sub\"\nTest = m.CountOfLines & \"|\" & Replace(m.Lines(2, 9), vbCrLf, \"|\")");
        Gives("lines put in, replaced, taken away", "1|2|3|4;1|two|3|4;1|3|4;1|3|4|5", Fresh + """"
            m.AddFromString "'1" & vbCrLf & "'2" & vbCrLf & "'4"
            m.InsertLines 3, "'3"
            Test = Replace(Replace(m.Lines(1, 9), vbCrLf, "|"), "'", "")
            m.ReplaceLine 2, "'two"
            Test = Test & ";" & Replace(Replace(m.Lines(1, 9), vbCrLf, "|"), "'", "")
            m.DeleteLines 2
            Test = Test & ";" & Replace(Replace(m.Lines(1, 9), vbCrLf, "|"), "'", "")
            m.InsertLines 99, "'5"
            Test = Test & ";" & Replace(Replace(m.Lines(1, 9), vbCrLf, "|"), "'", "")
            """");
        Gives("a line there is not", "!9", Fresh + "Test = m.Lines(1, 1)");
        const string Code = "Option Explicit\\nDim n\\n\\n' About A\\nSub A()\\nEnd Sub\\n\\nProperty Get P()\\nEnd Property\\nProperty Let P(v)\\nEnd Property\\nFunction B(x)\\nB = x\\nEnd Function";
        const string Placed = Fresh + "m.AddFromString Replace(\"" + Code + "\", \"\\n\", vbCrLf)\n";
        Gives("places of procedures", "2|3 4 5|7 8 2|10 10 2|12 12 3", Placed + """"
            Test = m.CountOfDeclarationLines & "|" & m.ProcStartLine("A", 0) & " " & m.ProcCountLines("A", 0) - 0 & " " & m.ProcBodyLine("a", 0)
            Test = Test & "|" & m.ProcStartLine("P", 3) & " " & m.ProcBodyLine("P", 3) & " " & m.ProcCountLines("P", 3) - 1
            Test = Test & "|" & m.ProcStartLine("P", 1) & " " & m.ProcBodyLine("P", 1) & " " & m.ProcCountLines("P", 1)
            Test = Test & "|" & m.ProcStartLine("B", 0) & " " & m.ProcBodyLine("B", 0) & " " & m.ProcCountLines("B", 0)
            """");
        Gives("procedures of lines", " 0,A 0,A 0,P 3,P 1,B 0,!35", Placed + """"
            Dim i, k As Long
            For Each i In Array(1, 4, 5, 8, 10, 13)
            Test = Test & m.ProcOfLine(i, k) & " " & k & ","
            Next
            i = m.ProcBodyLine("P", 2)
            """");
        Gives("a text is found", "True 13 1 13 6|False|True 5 5 5 6|True 8 14 8 15", Placed + """"
            Dim a As Long, b As Long, c As Long, d As Long
            a = 1: b = 1: c = -1: d = -1
            Test = m.Find("b = x", a, b, c, d) & " " & a & " " & b & " " & c & " " & d
            a = 1: b = 1: c = -1: d = -1
            Test = Test & "|" & m.Find("B = X", a, b, c, d, False, True)
            a = 5: b = 1: c = -1: d = -1
            Test = Test & "|" & m.Find("a", a, b, c, d, True) & " " & a & " " & b & " " & c & " " & d
            a = 1: b = 1: c = -1: d = -1
            Test = Test & "|" & m.Find("P", a, b, c, d, True, True) & " " & a & " " & b & " " & c & " " & d
            """");
    }

    void Components()
    {
        Gives("the components of a workbook", "ThisWorkbook 100,Sheet1 100,Module1 1,|3|VBAProject|0|100", """"
            Dim c
            For Each c In ThisWorkbook.VBProject.VBComponents
            Test = Test & c.Name & " " & c.Type & ","
            Next
            With ThisWorkbook.VBProject
            Test = Test & "|" & .VBComponents.Count & "|" & .Name & "|" & .Protection & "|" & .Type
            End With
            """");
        Gives("components come and go", "Module2 Class1 UserForm1|7|5 9 5|7", """"
            Dim all, c, n
            Set all = ThisWorkbook.VBProject.VBComponents
            Test = all.Add(1).Name & " " & all.Add(2).Name & " " & all.Add(3).Name
            all.Add 2
            Test = Test & "|" & all.Count
            On Error Resume Next
            all.Remove all("Sheet1")
            Test = Test & "|" & Err.Number
            Err.Clear
            Set c = all("Nobody")
            Test = Test & " " & Err.Number
            Err.Clear
            all.Add 77
            Test = Test & " " & Err.Number
            Test = Test & "|" & all.Count
            """", after: (book, _) => Is("the workbook has them", "ThisWorkbook Sheet1 Module1 Module2 Class1 UserForm1 Class2", string.Join(" ", book.Macros!.Modules.Select(m => m.Name))));
        Gives("names and what goes with them", "Data|!32813", """"
            With ThisWorkbook.VBProject.VBComponents
            .Item("Sheet1").Name = "Data"
            Test = Worksheets(1).CodeName & "|"
            .Add(1).Name = "Module1"
            End With
            """");
        Gives("properties of components", "Module1|Sheet1 Sheet1|1 2|Sales", """"
            Dim c, p
            With ThisWorkbook.VBProject
            Test = .VBComponents("Module1").Properties("Name") & "|"
            Set c = .VBComponents("Sheet1")
            Test = Test & c.Properties("_CodeName") & " " & c.Properties("Name").Value & "|"
            Set c = .VBComponents.Add(2)
            Test = Test & c.Properties("Instancing").Value
            c.Properties("Instancing") = 2
            Test = Test & " " & c.Properties("Instancing").Value & "|"
            .VBComponents("Sheet1").Properties("Name").Value = "Sales"
            End With
            Test = Test & Worksheets(1).Name
            """");
    }

    void Running()
    {
        Gives("a macro written by a macro runs", "42|43", """"
            With ThisWorkbook.VBProject.VBComponents.Add(1)
            .Name = "Made"
            .CodeModule.AddFromString "Function Answer(n)" & vbLf & "Answer = 41 + n" & vbLf & "End Function"
            End With
            Test = Application.Run("Answer", 1) & "|"
            Test = Test & Application.Run("Made.Answer", 2)
            """");
        Gives("what runs goes on with its old code", "old new|new", """"
            Dim m
            Set m = ThisWorkbook.VBProject.VBComponents("Module1").CodeModule
            ThisWorkbook.VBProject.VBComponents.Add(1).CodeModule.AddFromString "Function Which()" & vbLf & "Which = ""new""" & vbLf & "End Function"
            m.ReplaceLine m.ProcBodyLine("Own", 0) + 1, "Own = ""new"""
            Test = Own() & " " & Application.Run("Which") & "|" & Application.Run("Module2.Which")
            """", "Function Own()\nOwn = \"old\"\nEnd Function", (book, _) => Is("the next run has the new code", "new", Run(book.Application!, "Own").ToText()));
        Gives("variables of what runs stay", "5", """"
            Static Number
            Number = 5
            ThisWorkbook.VBProject.VBComponents.Add 1
            Test = Number
            """");
        Gives("a class written by a macro", "7", """"
            With ThisWorkbook.VBProject.VBComponents.Add(2)
            .Name = "Box"
            .CodeModule.AddFromString "Public Value" & vbLf & "Private Sub Class_Initialize()" & vbLf & "Value = 7" & vbLf & "End Sub"
            End With
            ThisWorkbook.VBProject.VBComponents.Add(1).CodeModule.AddFromString "Function Make()" & vbLf & "Set Make = New Box" & vbLf & "End Function"
            Dim b
            Set b = Application.Run("Make")
            Test = b.Value
            """");
        Gives("a workbook a macro made gets macros and runs them", "Hello|3", """"
            Dim b
            Set b = Workbooks.Add
            Test = ""
            b.VBProject.VBComponents.Add(1).CodeModule.AddFromString "Function Greet()" & vbLf & "Greet = ""Hello""" & vbLf & "End Function"
            Test = Application.Run("'" & b.Name & "'!Greet") & "|" & b.VBProject.VBComponents.Count
            """");
        Gives("events written by a macro come at once", "changed A1", """"
            With ThisWorkbook.VBProject.VBComponents(ActiveSheet.CodeName).CodeModule
            .InsertLines .CreateEventProc("Change", "Worksheet") + 1, "    If Target.Column = 1 Then Range(""B1"").Value = ""changed "" & Target.Address(False, False)"
            End With
            Application.EnableEvents = True
            Range("A1").Value = 1
            Test = Range("B1").Value
            """");
    }

    void Handlers()
    {
        Gives("the empty procedure of an event", "2|Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)||End Sub|!57017", """"
            Dim m
            Set m = ThisWorkbook.VBProject.VBComponents("Sheet1").CodeModule
            m.AddFromString "Option Explicit"
            Test = m.CreateEventProc("BeforeDoubleClick", "Worksheet") - 1 & "|" & Replace(m.Lines(3, 3), vbCrLf, "|") & "|"
            m.CreateEventProc "BeforeDoubleClick", "Worksheet"
            """");
        Gives("events of what else is heard", "Class_Terminate|Book_BeforeClose|!57017", """"
            Dim m
            Set m = ThisWorkbook.VBProject.VBComponents.Add(2).CodeModule
            m.AddFromString "Private WithEvents Book As Workbook"
            Test = m.ProcOfLine(m.CreateEventProc("Terminate", "Class"), 0) & "|" & m.ProcOfLine(m.CreateEventProc("BeforeClose", "Book"), 0) & "|"
            m.CreateEventProc "Nothing", "Book"
            """");
    }

    void Files()
    {
        Gives("a module goes into a file and comes back", "Tools|Sub T()|End Sub", """"
            With ThisWorkbook.VBProject.VBComponents
            .Add(1).Name = "Tools"
            .Item("Tools").CodeModule.AddFromString "Sub T()" & vbLf & "End Sub"
            .Item("Tools").Export "C:\Work\tools.bas"
            .Remove .Item("Tools")
            With .Import("C:\Work\tools.bas")
            Test = .Name & "|" & Replace(.CodeModule.Lines(1, 9), vbCrLf, "|")
            End With
            End With
            """", after: (_, host) => Is("the file is one of the editor", true, System.Text.Encoding.Latin1.GetString(host.Disk.Read(@"C:\Work\tools.bas")).StartsWith("Attribute VB_Name = \"Tools\"\r\n", StringComparison.Ordinal)));
        Gives("a dialog goes into two files", "Box|Hello|2", """"
            Dim c
            With ThisWorkbook.VBProject.VBComponents
            Set c = .Add(3)
            c.Name = "Box"
            c.Designer.Controls.Add("Forms.Label.1", "Greeting").Caption = "Hello"
            c.Designer.Controls.Add "Forms.TextBox.1"
            c.Export "C:\Work\other.frm"
            .Remove c
            Set c = .Import("C:\Work\other.frm")
            End With
            Test = c.Name & "|" & c.Designer.Controls("Greeting").Caption & "|" & c.Designer.Controls.Count
            """", after: (_, host) => Is("the second file is named in the first", true, System.Text.Encoding.Latin1.GetString(host.Disk.Read(@"C:\Work\other.frm")).Contains("\"other.frx\":0000", StringComparison.Ordinal)));
        Gives("text from a file", "3|!53", """"
            Dim n, m
            n = FreeFile
            Open "C:\Work\lines.txt" For Output As #n
            Print #n, "Attribute VB_Name = ""Foreign"""
            Print #n, "Sub S()"
            Print #n, "Beep"
            Print #n, "End Sub"
            Close #n
            Set m = ThisWorkbook.VBProject.VBComponents.Add(1).CodeModule
            m.AddFromFile "C:\Work\lines.txt"
            Test = m.CountOfLines & "|"
            m.AddFromFile "C:\Work\none.txt"
            """");
    }

    void Dialogs()
    {
        Gives("a dialog is designed, shown and heard", "clicked Tom|cmdOK,txtName,|60 24", """"
            Dim c As Object, b As MSForms.CommandButton, t As MSForms.TextBox, x
            Set c = ThisWorkbook.VBProject.VBComponents.Add(3)
            c.Properties("Caption") = "Name"
            c.Properties("Width") = 212
            c.Properties("Height") = 129.25
            Set b = c.Designer.Controls.Add("Forms.CommandButton.1", "cmdOK")
            b.Caption = "OK"
            b.Left = 20
            b.Width = 60
            b.Default = True
            b.Font.Bold = True
            Set t = c.Designer.Controls.Add("Forms.TextBox.1")
            t.Name = "txtName"
            t.Top = 40
            t.Text = "Tom"
            c.CodeModule.InsertLines c.CodeModule.CreateEventProc("Click", "cmdOK") + 1, "Me.Tag = ""clicked "" & txtName.Text: Me.Hide"
            With VBA.UserForms.Add(c.Name)
            .cmdOK.Value = True
            Test = .Tag & "|"
            End With
            For Each x In c.Designer.Controls
            Test = Test & x.Name & ","
            Next
            Test = Test & "|" & c.Designer.Controls("cmdOK").Width & " " & b.Height
            """", after: (book, _) =>
            {
                using var again = Workbook.Open(book.ToArray(WorkbookFormat.OpenXml));
                var form = again.Macros!["UserForm1"]!.Form!;
                var ok = form.Find("cmdOK")!;
                Is("the design is in the file", ("Name", 200.0, 100.0, "OK", 20.0, 60.0, true, true), (form.Caption, form.Width, form.Height, ok.Caption, ok.Left, ok.Width, (bool)ok["Default"]!, ok.Font!.Bold));
                Is("and the other control", ("txtName", 40.0, "Tom"), (form.Controls[1].Name, form.Controls[1].Top, (string)form.Controls[1].Value!));
            });
        Gives("controls in frames and on pages, taken away again", "4 1 3|2 Third|3", """"
            Dim d, f, p
            Set d = ThisWorkbook.VBProject.VBComponents.Add(3).Designer
            Set f = d.Controls.Add("Forms.Frame.1")
            f.Controls.Add "Forms.CheckBox.1", "Inner"
            Set p = d.Controls.Add("Forms.MultiPage.1")
            p.Pages.Add "Third"
            p.Pages("Third").Controls.Add "Forms.Label.1"
            Test = d.Controls.Count & " " & f.Controls.Count & " " & p.Pages.Count
            p.Pages.Remove 0
            Test = Test & "|" & p.Pages.Count & " " & p.Pages(1).Name
            d.Controls.Remove "Inner"
            Test = Test & "|" & d.Controls.Count
            """", after: (book, _) => Is("the design has the same", "Frame1 MultiPage1 Page2 Third Label1", string.Join(" ", book.Macros!["UserForm1"]!.Form!.All.Select(c => c.Name))));
        Gives("properties of the window", "False|0|50|380", """"
            Dim c
            Set c = ThisWorkbook.VBProject.VBComponents.Add(3)
            c.Properties("ShowModal") = False
            c.Properties("StartUpPosition") = 0
            c.Properties("Left") = 50
            Test = c.Properties("ShowModal") & "|" & c.Properties("StartUpPosition") & "|" & c.Properties("Left") & "|"
            On Error Resume Next
            c.Properties("StartUpPosition") = 9
            Test = Test & Err.Number
            """");
    }

    void References()
    {
        Gives("references", "VBA True,Excel True,|Scripting 1.0 False|{420B2830-E718-11CF-893D-00A0C9054228}|3|!32813", """"
            Dim r
            With ThisWorkbook.VBProject.References
            For Each r In ThisWorkbook.VBProject.References
            If r.BuiltIn Then Test = Test & r.Name & " " & r.BuiltIn & ","
            Next
            Do While .Count > 2
            .Remove .Item(.Count)
            Loop
            Set r = .AddFromGuid("{420B2830-E718-11CF-893D-00A0C9054228}", 1, 0)
            Test = Test & "|" & r.Name & " " & r.Major & "." & r.Minor & " " & r.IsBroken & "|" & r.Guid & "|" & .Count & "|"
            .AddFromGuid r.Guid, 1, 0
            End With
            """");
        Gives("the library of projects itself", "4|2", """"
            ThisWorkbook.VBProject.References.AddFromGuid "{0002E157-0000-0000-C000-000000000046}", 5, 3
            ThisWorkbook.VBProject.VBComponents.Add(1).CodeModule.AddFromString Replace("Function Counted()\nDim p As VBIDE.VBProject\nSet p = ThisWorkbook.VBProject\nCounted = p.VBComponents.Count & ""|"" & vbext_ct_ClassModule\nEnd Function", "\n", vbLf)
            Test = Application.Run("Counted")
            """");
    }

    void Kept()
    {
        var (book, excel, _) = New("Sub Change()\nWith ThisWorkbook.VBProject.VBComponents\n.Add(1).CodeModule.AddFromString \"' new\"\n.Item(\"Module1\").CodeModule.InsertLines 1, \"' first\"\nEnd With\nEnd Sub");
        var before = string.Join('|', book.Macros!.Modules.Select(m => m.Name + m.Code));
        book.History.Begin("The step before");
        Run(excel, "Change");
        Is("a macro changed the project", true, book.Macros["Module2"] is { Code: "' new\r\n" } && book.Macros["Module1"]!.Code.StartsWith("' first\r\n", StringComparison.Ordinal));
        using (var again = Workbook.Open(book.ToArray(WorkbookFormat.OpenXml)))
            Is("the file has it", "' new\r\n", again.Macros!["Module2"]?.Code);
        book.History.Undo();
        Is("taken back", before, string.Join('|', book.Macros!.Modules.Select(m => m.Name + m.Code)));
    }
}
