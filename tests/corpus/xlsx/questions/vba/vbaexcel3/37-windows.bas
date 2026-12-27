' Several windows of a workbook: each has a sheet of its own in front, its own selection and its own panes.
Option Explicit
Private said As String

Private Function V(x As Object) As String
    Dim t As String
    On Error Resume Next
    t = "[" & x.WindowNumber & " " & x.ActiveSheet.Index
    t = t & " " & x.ActiveCell.Address(0, 0)
    t = t & " " & x.Selection.Address(0, 0)
    t = t & " " & x.RangeSelection.Address(0, 0)
    t = t & " r" & x.ScrollRow & " s" & x.SelectedSheets.Count
    t = t & " f" & CLng(x.FreezePanes) & " p" & x.Panes.Count & "]"
    V = t
End Function

Private Sub A(label As String, b As Object, x As Object, y As Object)
    Dim t As String
    On Error Resume Next
    t = label & ": " & V(x) & V(y)
    t = t & " in front " & ActiveWindow.WindowNumber
    t = t & " sheet " & ActiveSheet.Index & " book's " & b.ActiveSheet.Index
    t = t & " cell " & ActiveCell.Address(0, 0)
    t = t & " sel " & Selection.Address(0, 0)
    said = said & t & vbLf
End Sub

Function Fronts() As String
    Dim b As Object, x As Object, y As Object, i As Long
    said = ""
    Set b = Workbooks.Add
    Do While b.Worksheets.Count < 3
        b.Worksheets.Add After:=b.Worksheets(b.Worksheets.Count)
    Loop
    b.Worksheets(1).Activate
    b.Worksheets(1).Range("C3:D4").Select
    ActiveWindow.ScrollRow = 2
    Set x = ActiveWindow
    Set y = x.NewWindow
    A "new", b, x, y
    b.Worksheets(1).Range("B5").Select
    A "selected in 2", b, x, y
    b.Worksheets(2).Activate
    A "sheet 2 in 2", b, x, y
    b.Worksheets(2).Range("F6:G7").Select
    A "selected there", b, x, y
    x.Activate
    A "back to 1", b, x, y
    b.Worksheets(Array(1, 3)).Select
    A "two sheets in 1", b, x, y
    b.Worksheets(1).Select
    b.Worksheets(1).Range("D9").Select
    y.Activate
    A "to 2", b, x, y
    b.Worksheets(1).Activate
    A "sheet 1 in 2", b, x, y
    b.Worksheets(2).Activate
    x.Activate
    On Error Resume Next
    Err.Clear
    y.FreezePanes = True
    said = said & "E" & Err.Number & " "
    Err.Clear
    A "frozen 2 from 1", b, x, y
    y.ScrollRow = 12
    said = said & "E" & Err.Number & " "
    Err.Clear
    A "scrolled 2 from 1", b, x, y
    y.FreezePanes = False
    y.ScrollRow = 1
    Err.Clear
    b.Worksheets(2).Visible = False
    A "sheet 2 hidden", b, x, y
    b.Worksheets(2).Visible = True
    y.Activate
    b.Worksheets(3).Activate
    b.Worksheets(3).Range("H8").Select
    x.Activate
    A "sheet 3 in 2", b, x, y
    b.Worksheets(3).Delete
    said = said & "E" & Err.Number & " "
    Err.Clear
    A "sheet 3 deleted", b, x, y
    y.Activate
    b.Worksheets(2).Activate
    b.Worksheets(2).Range("K11").Select
    x.Activate
    b.Worksheets.Add Before:=b.Worksheets(1)
    A "added in 1", b, x, y
    b.Close False
    Fronts = said
End Function

Function Shared_Sheet() As String
    Dim b As Object, x As Object, y As Object
    Set b = Workbooks.Add
    Do While b.Worksheets.Count < 3
        b.Worksheets.Add After:=b.Worksheets(b.Worksheets.Count)
    Loop
    b.Worksheets(1).Activate
    Set x = ActiveWindow
    Set y = x.NewWindow
    b.Worksheets(2).Activate
    x.Activate
    said = ""
    On Error Resume Next
    ' a sheet activated that is in front in the other window
    b.Worksheets(2).Activate
    A "2 in both", b, x, y
    b.Worksheets(2).Range("C4").Select
    A "C4 in 1", b, x, y
    y.Activate
    A "to 2", b, x, y
    b.Worksheets(2).Range("A1").Value = "x"
    b.Worksheets(2).Rows(2).Insert
    A "row put in", b, x, y
    x.Activate
    A "to 1", b, x, y
    b.Windows(2).ActiveSheet.Range("B2").Select
    said = said & "E" & Err.Number & vbLf
    Err.Clear
    A "B2 of the other's", b, x, y
    b.Worksheets(1).Activate
    y.ActiveSheet.Range("B7").Select
    said = said & "E" & Err.Number & vbLf
    Err.Clear
    A "B7 of the other's", b, x, y
    b.Worksheets(3).Range("B7").Select
    said = said & "E" & Err.Number & vbLf
    Err.Clear
    Application.Goto b.Worksheets(3).Range("E5")
    A "gone to 3", b, x, y
    said = said & x.ActivePane.Index & " " & y.ActivePane.VisibleRange.Row & " " & y.VisibleRange.Row & vbLf
    said = said & x.ActiveSheetView.Sheet.Index & " " & y.ActiveSheetView.Sheet.Index & " " & y.SheetViews.Count & " " & y.SheetViews(1).Sheet.Index & vbLf
    b.Close False
    Shared_Sheet = said
End Function
