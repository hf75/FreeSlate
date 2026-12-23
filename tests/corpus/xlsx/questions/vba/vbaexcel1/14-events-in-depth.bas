' Events within events, errors that cross them, and macros called by name.
'== ThisWorkbook
Option Explicit
Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    Note "book activate"
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    If what = "deep" Then Exit Sub
    Note "book change " & Target.Address(0, 0)
End Sub

'== Sheet1
Option Explicit
Private Sub Worksheet_Change(ByVal Target As Range)
    Dim old As Variant
    Select Case what
        Case "deep"
            depth = depth + 1
            If depth > deepest Then deepest = depth
            count = count + 1
            If count < 1500 Then Target.Value = count
            depth = depth - 1
        Case "undo"
            Application.EnableEvents = False
            old = Target.Value
            Application.Undo
            Note "old " & Target.Value
            Target.Value = old
            Application.EnableEvents = True
        Case "stamp"
            If Target.Column <> 1 Then Exit Sub
            Application.EnableEvents = False
            Target.Offset(0, 1).Value = "seen"
            Application.EnableEvents = True
        Case "each"
            Dim c As Range
            For Each c In Target
                Note c.Address(0, 0) & "=" & c.Value
            Next
        Case "count"
            Note Target.Count & " " & Target.Areas.Count & " " & Target.Cells(1).Address(0, 0) & " " & Target.Rows.Count & "x" & Target.Columns.Count
        Case "other"
            Note "change " & Target.Address(0, 0)
            what = "more"
            Worksheets(2).Range("A1").Value = 1
            Note "after"
    End Select
End Sub

Private Sub Worksheet_Activate()
    Note "activate"
    If what = "leave" Then
        what = ""
        Worksheets(2).Activate
        Note "left " & ActiveSheet.Index
    End If
End Sub

Private Sub Worksheet_Deactivate()
    Note "deactivate " & ActiveSheet.Index
End Sub

Public Function Told(ByVal x As String) As String
    Told = "told " & x
End Function

'== Module1
Option Explicit
Public what As String, count As Long, depth As Long, deepest As Long
Private notes As String

Public Sub Note(ByVal text As String)
    notes = notes & text & vbLf
End Sub

Private Function Noted() As String
    Noted = notes
    If Len(notes) = 0 Then Noted = "nothing"
    notes = ""
    what = ""
End Function

Private Sub Begin(ByVal how As String)
    Dim i As Long
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    ThisWorkbook.Activate
    For i = Sheets.Count To 2 Step -1
        Sheets(i).Delete
    Next
    Worksheets.Add After:=Sheet1
    Sheet1.Activate
    Sheet1.Cells.Clear
    Sheet1.Range("A1").Select
    what = how
    count = 0
    depth = 0
    deepest = 0
    notes = ""
    Application.EnableEvents = True
End Sub

Public Function ChangesItsOwnCell() As String
    Begin "deep"
    Sheet1.Range("A1").Value = 1
    ChangesItsOwnCell = count & " " & deepest & " " & Sheet1.Range("A1").Value
    what = ""
End Function

Public Function Stamped() As String
    Begin "stamp"
    Sheet1.Range("A1:A3").Value = 1
    Sheet1.Range("D4").Value = 1
    Stamped = Noted() & Application.CountA(Sheet1.Cells) & Sheet1.Range("B3").Value
End Function

Public Function EachCell() As String
    Begin "each"
    Sheet1.Range("A1:B2").Value = [{1,2;3,4}]
    Sheet1.Range("A1,C1").ClearContents
    EachCell = Noted()
End Function

Public Function Counted() As String
    Begin "count"
    Sheet1.Range("A1:B2").Value = 1
    Sheet1.Range("A1:B1,D4").Value = 1
    Sheet1.Rows(3).Insert
    Sheet1.Range("A1:C1").Copy Sheet1.Range("D7:I8")
    Sheet1.Columns("C").ClearContents
    Counted = Noted()
End Function

Public Function ChangesAnotherSheet() As String
    Begin "other"
    Sheet1.Range("A1").Value = 1
    ChangesAnotherSheet = Noted()
End Function

Public Function LeavesAtOnce() As String
    Begin ""
    Worksheets(2).Activate
    Note "-"
    what = "leave"
    Sheet1.Activate
    LeavesAtOnce = Noted() & ActiveSheet.Index
End Function

Public Sub FailsOpenly()
    Err.Raise 1000, "own", "stop"
End Sub

Public Function Divides(ByVal x As Double, ByVal y As Double) As Double
    Divides = x / y
End Function

Public Function FailsUnderRun() As String
    On Error Resume Next
    Application.Run "FailsOpenly"
    FailsUnderRun = Err.Number & Err.Source & Err.Description
End Function

Public Function FailsUnderRunHandled() As String
    On Error GoTo there
    Application.Run "Divides", 1, 0
    FailsUnderRunHandled = "none"
    Exit Function
there:
    FailsUnderRunHandled = Err.Number & "|" & Err.Description
End Function

Public Sub HandlesItself()
    On Error Resume Next
    Err.Raise 1000, "own", "stop"
End Sub

Public Function CalledByName() As String
    Dim r As Variant
    On Error Resume Next
    Application.Run "HandlesItself"
    CalledByName = Err.Number & Err.Source
    Err.Clear
    r = Application.Run("Module1.Divides", 1, 4)
    CalledByName = CalledByName & "|" & Err.Number & "|" & r
    Err.Clear
    r = Application.Run("'" & ThisWorkbook.Name & "'!Module1.Divides", 3, 4)
    CalledByName = CalledByName & "|" & Err.Number & "|" & r
    Err.Clear
    r = Application.Run(ThisWorkbook.Name & "!Divides", 5, 4)
    CalledByName = CalledByName & "|" & Err.Number & "|" & r
    Err.Clear
    Application.Run "Hidden"
    CalledByName = CalledByName & "|" & Err.Number & "|" & Noted()
End Function

Private Sub Hidden()
    Note "hidden"
End Sub

Public Function CalledInSheet() As String
    Dim r As Variant
    On Error Resume Next
    r = Application.Run("Sheet1.Told", "x")
    CalledInSheet = Err.Number & TypeName(r) & r
    Err.Clear
    Application.Run "Sheet1.Worksheet_Activate"
    CalledInSheet = CalledInSheet & "|" & Err.Number & Noted()
End Function
