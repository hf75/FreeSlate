' How the project of macros is refused to macros: the user does not trust such access here, and that stays so. What the objects do then could not be asked.
Option Explicit

Function Refused() As String
    Dim o As Object, s As String
    On Error Resume Next
    Set o = ThisWorkbook.VBProject
    P Err.Number
    P o Is Nothing
    Err.Clear
    s = ThisWorkbook.VBProject.Name
    P Err.Number
    Err.Clear
    s = Workbooks(ThisWorkbook.Name).VBProject.VBComponents.Count
    P Err.Number
    Err.Clear
    P ThisWorkbook.HasVBProject
    Refused = Done
End Function

Function Editor() As String
    Dim o As Object, n As Long
    On Error Resume Next
    Set o = Application.VBE
    P Err.Number
    P o Is Nothing
    Err.Clear
    n = Application.VBE.VBProjects.Count
    P Err.Number
    Err.Clear
    Application.VBE.MainWindow.Visible = False
    P Err.Number
    Editor = Done
End Function

Function NewBook() As String
    Dim b As Workbook, o As Object
    On Error Resume Next
    Set b = Workbooks.Add
    P b.HasVBProject
    Set o = b.VBProject
    P Err.Number
    P b.HasVBProject
    b.Close False
    NewBook = Done
End Function
