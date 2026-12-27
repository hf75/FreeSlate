using FreeSlate;
using FreeSlate.Vba;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>What extensions of the editor of macros ask of it: its menus, the events of a command put there and of references, the windows docked in others; and the windows of a workbook without macros.</summary>
sealed class EditorSteps : SmallSteps
{
    public override string Name => "editor";

    public override void Run(string folder)
    {
        Extensions();
        Windows();
    }

    void Extensions()
    {
        using var book = Workbook.Create("Data");
        var excel = new ExcelApplication { TrustsProjects = true };
        excel.Open(book);
        var macros = book.AddMacros();
        macros.AddReference(VbaReference.To("VBIDE", new Guid("0002E157-0000-0000-C000-000000000046"), 5, 3));
        macros.Add(VbaModuleKind.Class, "Ears").Code = """
            Public WithEvents Command As VBIDE.CommandBarEvents
            Public WithEvents Own As VBIDE.ReferencesEvents
            Public WithEvents Every As VBIDE.ReferencesEvents
            Public Heard As String
            Private Sub Command_Click(ByVal CommandBarControl As Object, handled As Boolean, CancelDefault As Boolean)
                Heard = Heard & "click " & CommandBarControl.Caption & ";"
            End Sub
            Private Sub Own_ItemAdded(ByVal Reference As VBIDE.Reference)
                Heard = Heard & "own +" & Reference.Name & ";"
            End Sub
            Private Sub Every_ItemAdded(ByVal Reference As VBIDE.Reference)
                Heard = Heard & "every +" & Reference.Name & ";"
            End Sub
            Private Sub Every_ItemRemoved(ByVal Reference As VBIDE.Reference)
                Heard = Heard & "every -" & Reference.Name & ";"
            End Sub
            """;
        macros.Add(VbaModuleKind.Standard, "Macros").Code = """
            Dim ears As New Ears
            Function Menus() As String
                Dim c
                For Each c In Application.VBE.CommandBars("Menu Bar").Controls
                    Menus = Menus & Replace(c.Caption, "&", "") & " "
                Next
            End Function
            Function Clicked() As String
                Dim button
                Set button = Application.VBE.CommandBars("Menu Bar").Controls(8).Controls.Add(1)
                button.Caption = "Tidy up"
                Set ears.Command = Application.VBE.Events.CommandBarEvents(button)
                button.Execute
                Clicked = ears.Heard & " " & Application.VBE.CommandBars.Count & " " & Application.VBE.CommandBars("Menu Bar").Index
                button.Delete
            End Function
            Function Referred() As String
                Dim r
                ears.Heard = ""
                Set ears.Own = Application.VBE.Events.ReferencesEvents(ThisWorkbook.VBProject)
                Set ears.Every = Application.VBE.Events.ReferencesEvents(Nothing)
                Set r = ThisWorkbook.VBProject.References.AddFromGuid("{420B2830-E718-11CF-893D-00A0C9054228}", 1, 0)
                ThisWorkbook.VBProject.References.Remove r
                Referred = ears.Heard
            End Function
            Function Others() As String
                With Application.VBE
                    Others = .Addins.Count & " " & .MainWindow.LinkedWindows.Count & " " & ThisWorkbook.VBProject.VBComponents(1).Properties.Application.Version
                End With
            End Function
            """;
        var german = book.Culture.Language.Name == "de";
        Is("menus of the editor", german ? "Datei Bearbeiten Ansicht Einfügen Format Testen Ausführen Extras Add-Ins Fenster ? " : "File Edit View Insert Format Debug Run Tools Add-Ins Window Help ", macros.Run("Macros.Menus").ToText());
        Is("a command of an extension", "click Tidy up; 16 1", macros.Run("Macros.Clicked").ToText());
        Is("references", "own +Scripting;every +Scripting;every -Scripting;", macros.Run("Macros.Referred").ToText());
        Is("what is none", "0 0 7.01", macros.Run("Macros.Others").ToText());
    }

    void Windows()
    {
        using var book = Workbook.Create("Data");
        var (data, more) = (book.Sheets[0], book.AddSheet("More"));
        data.Activate();
        data.Select("B2:C3");
        var second = book.NewWindow();
        Is("the first stays in front", 0, book.FrontWindow);
        book.FrontWindow = second;
        Is("nothing selected in a new one", "A1", data.ActiveCell.ToString());
        data.Select("D4");
        data.FreezePanes(1, 0);
        more.Activate();
        more.Select("E5");
        Is("the second's", "More E5", $"{book.ActiveSheet.Name} {more.ActiveCell}");
        book.FrontWindow = 0;
        Is("the first's", "Data B2 0 A1", $"{book.ActiveSheet.Name} {data.ActiveCell} {data.FrozenRows} {more.ActiveCell}");
        var again = Workbook.Open(book.ToArray());
        Is("saved", "Data More", $"{again.ActiveSheetIn(0).Name} {again.ActiveSheetIn(1).Name}");
        again.FrontWindow = 1;
        Is("and selected", "D4 1 E5", $"{again.Sheets[0].ActiveCell} {again.Sheets[0].FrozenRows} {again.Sheets[1].ActiveCell}");
        again.CloseWindow(0);
        Is("closed in front of it", "0 1 More", $"{again.FrontWindow} {again.Windows.Count} {again.ActiveSheet.Name}");
        Is("one tab selected", 1, again.SelectedSheets.Count);
        Refused<ArgumentOutOfRangeException>("no such window", () => again.FrontWindow = 1);
    }
}
