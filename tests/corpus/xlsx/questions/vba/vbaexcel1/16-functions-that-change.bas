' What functions in cells may do to the workbook: each attempt with the error behind it and what is different afterwards.
'== Module1
Option Explicit
Private before As String

Public Function Attempt(ByVal i As Long) As Long
    Dim r As Range, h As Range, v As Variant
    Set r = Range("A1")
    Set h = Range("H1")
    On Error Resume Next
    Select Case i
        Case 1: h.Value = 5
        Case 2: h.Value2 = 5
        Case 3: h.Formula = "=1"
        Case 4: h.FormulaR1C1 = "=1"
        Case 5: h.FormulaLocal = "=1"
        Case 6: h.FormulaArray = "=1"
        Case 7: h.Formula2 = "=1"
        Case 8: h.NumberFormat = "0.00"
        Case 9: h.ColumnWidth = 30
        Case 10: h.RowHeight = 40
        Case 11: h.EntireRow.Hidden = True
        Case 12: h.HorizontalAlignment = xlCenter
        Case 13: h.Style = "Comma"
        Case 14: h.WrapText = True
        Case 15: h.Font.Size = 20
        Case 16: h.Interior.Color = 255
        Case 17: h.Borders.LineStyle = xlContinuous
        Case 18: h.Name = "made"
        Case 19: h.MergeCells = True
        Case 20: Range("H1:I1").MergeCells = True
        Case 21: r.Activate
        Case 22: r.Select
        Case 23: h.AddComment "x"
        Case 24: r.AutoFill Range("A1:C1")
        Case 25: Range("A1:A3").AutoFilter 1, 3
        Case 26: r.EntireColumn.AutoFit
        Case 27: h.BorderAround xlContinuous
        Case 28: r.Clear
        Case 29: r.ClearContents
        Case 30: r.ClearFormats
        Case 31: r.ClearComments
        Case 32: r.Copy h
        Case 33: r.Cut h
        Case 34: r.Delete
        Case 35: r.EntireRow.Delete
        Case 36: Range("A1:A2").FillDown
        Case 37: r.EntireRow.Insert
        Case 38: r.Insert
        Case 39: Range("H1:I1").Merge
        Case 40: r.Replace "1", "2"
        Case 41: Range("A1:A3").RemoveDuplicates 1, xlNo
        Case 42: Range("A1:A3").Sort r, xlDescending
        Case 43: r.TextToColumns h
        Case 44: Rows("2:3").Group
        Case 45: r.Validation.Add xlValidateWholeNumber, xlValidAlertStop, xlBetween, "1", "9"
        Case 46: r.FormatConditions.Add xlCellValue, xlGreater, "=5"
        Case 47: r.Hyperlinks.Add r, "", "A2"
        Case 48: ActiveSheet.ListObjects.Add xlSrcRange, Range("A1:B3"), , xlYes
        Case 49: ActiveSheet.Shapes.AddShape 1, 10, 10, 50, 50
        Case 50: ActiveSheet.ChartObjects.Add 10, 10, 50, 50
        Case 51: ActiveSheet.Name = "Changed"
        Case 52: Worksheets.Add
        Case 53: ActiveSheet.Copy , ActiveSheet
        Case 54: ActiveSheet.Copy
        Case 55: ActiveSheet.Move
        Case 56: Workbooks.Add
        Case 57: ActiveSheet.Protect
        Case 58: ActiveSheet.ScrollArea = "A1:B5"
        Case 59: ActiveSheet.Tab.Color = 255
        Case 60: ActiveSheet.Outline.ShowLevels 1
        Case 61: ThisWorkbook.Names.Add "made", "=1"
        Case 62: ThisWorkbook.Names("own").Delete
        Case 63: ThisWorkbook.Names("own").Name = "other"
        Case 64: ThisWorkbook.Protect
        Case 65: ActiveWindow.Zoom = 50
        Case 66: ActiveWindow.DisplayGridlines = False
        Case 67: ActiveWindow.FreezePanes = True
        Case 68: ActiveWindow.ScrollRow = 5
        Case 69: Application.Goto h
        Case 70: Application.Calculate
        Case 71: Application.CalculateFull
        Case 72: Application.Iteration = True
        Case 73: Application.MaxIterations = 5
        Case 74: Application.Calculation = xlManual
        Case 75: Application.EnableEvents = False
        Case 76: Application.StatusBar = "x"
        Case 77: Application.Caption = "x"
        Case 78: Application.ScreenUpdating = False
        Case 79: Application.OnTime Now + 1, "Nothing"
        Case 80: Application.OnKey "{F5}", "Nothing"
        Case 81: ActiveSheet.PageSetup.CenterHeader = "x"
        Case 82: ThisWorkbook.CustomDocumentProperties.Add "made", False, 4, "x"
        Case 83: ThisWorkbook.Saved = True
        Case 84: ThisWorkbook.BuiltinDocumentProperties("Title").Value = "x"
        Case 85: ActiveSheet.CustomProperties.Add "made", "x"
        Case 86: r.ID = "x"
        Case 87: r.EntireRow.OutlineLevel = 2
        Case 88: ActiveSheet.Cells.Clear
        Case 89: Range("A1:B2").Value = Range("A2:B3").Value
        Case 90: r.Characters(1, 1).Font.Bold = True
        Case 91: r.NoteText "x"
        Case 92: r.GoalSeek 5, Range("A2")
        Case 93: Range("A1:A3").Subtotal 1, xlSum, Array(1)
        Case 94: Range("F1:G3").CreateNames True
        Case 95: ActiveSheet.EnableCalculation = False
        Case 96: ActiveSheet.Visible = xlSheetHidden
        Case 97: ActiveSheet.Calculate
        Case 98: r.Calculate
        Case 99: r.Dirty
        Case 100: r.Table h, h
        Case 101: Debug.Print "x"
        Case 102: ThisWorkbook.Activate
        Case 103: r.Locked = False
        Case 104: Set v = h.AddComment("x"): If IsEmpty(v) Then Attempt = 1: Exit Function
        Case 105: v = r.Copy(h)
        Case 106: Application.CutCopyMode = False
        Case 107: ActiveSheet.AutoFilterMode = False
        Case 108: h.UnMerge
        Case 109: h.InsertIndent 1
        Case 110: ActiveSheet.ResetAllPageBreaks
    End Select
    Attempt = Err.Number
End Function

Private Function State() As String
    Dim s As String, w As Worksheet
    On Error Resume Next
    Set w = ThisWorkbook.Sheets(1)
    s = "A1=" & w.Range("A1").Text & ";A2=" & w.Range("A2").Text & ";A3=" & w.Range("A3").Text & ";H1=" & w.Range("H1").Text & ";formula=" & w.Range("H1").Formula
    s = s & ";format=" & w.Range("H1").NumberFormat & ";width=" & w.Range("H1").ColumnWidth & ";height=" & w.Range("H1").RowHeight & ";hidden=" & CInt(w.Rows(1).Hidden)
    s = s & ";align=" & w.Range("H1").HorizontalAlignment & ";wrap=" & CInt(w.Range("H1").WrapText) & ";size=" & w.Range("H1").Font.Size & ";fill=" & w.Range("H1").Interior.ColorIndex & ";border=" & w.Range("H1").Borders(xlEdgeTop).LineStyle
    s = s & ";merged=" & CInt(w.Range("H1").MergeCells) & ";bold=" & CInt(w.Range("A1").Font.Bold) & ";locked=" & CInt(w.Range("A1").Locked) & ";widthA=" & w.Range("A1").ColumnWidth & ";level=" & w.Rows(1).OutlineLevel & w.Rows(2).OutlineLevel
    s = s & ";comments=" & w.Comments.Count & ";shapes=" & w.Shapes.Count & ";tables=" & w.ListObjects.Count & ";links=" & w.Hyperlinks.Count & ";rules=" & w.Cells.FormatConditions.Count & ";filter=" & CInt(w.AutoFilterMode)
    s = s & ";sheet=" & w.Name & ";sheets=" & ThisWorkbook.Sheets.Count & ";books=" & Workbooks.Count & ";protected=" & CInt(w.ProtectContents) & ";area=" & w.ScrollArea & ";tab=" & w.Tab.ColorIndex
    s = s & ";names=" & ThisWorkbook.Names.Count & ";own=" & ThisWorkbook.Names("own").Name & ";structure=" & CInt(ThisWorkbook.ProtectStructure)
    s = s & ";zoom=" & ActiveWindow.Zoom & ";lines=" & CInt(ActiveWindow.DisplayGridlines) & ";frozen=" & CInt(ActiveWindow.FreezePanes) & ";cell=" & ActiveCell.Address
    s = s & ";iteration=" & CInt(Application.Iteration) & ";most=" & Application.MaxIterations & ";calculation=" & Application.Calculation & ";events=" & CInt(Application.EnableEvents) & ";status=" & (Application.StatusBar = "x") & ";screen=" & CInt(Application.ScreenUpdating)
    s = s & ";props=" & ThisWorkbook.CustomDocumentProperties.Count & ";title=" & ThisWorkbook.BuiltinDocumentProperties("Title").Value & ";own=" & w.CustomProperties.Count & ";id=" & w.Range("A1").ID & ";calculates=" & CInt(w.EnableCalculation) & ";visible=" & w.Visible
    s = s & ";header=" & w.PageSetup.CenterHeader
    State = s
End Function

Private Function Differences(ByVal a As String, ByVal b As String) As String
    Dim x() As String, y() As String, i As Long
    x = Split(a, ";")
    y = Split(b, ";")
    For i = 0 To UBound(x)
        If x(i) <> y(i) Then Differences = Differences & " " & y(i)
    Next
End Function

Private Sub Begin()
    Application.DisplayAlerts = False
    ThisWorkbook.Activate
    ThisWorkbook.Sheets(1).Activate
    ActiveSheet.Cells.Clear
    Range("A1").Value = 100
    Range("A2").Value = 3
    Range("A3").Value = "text"
    Range("B1").Value = 1
    ThisWorkbook.Names.Add "own", "=Sheet1!$A$2"
    Range("A5").Select
End Sub

Private Sub Try(ByVal i As Long)
    Dim s As String
    Begin
    before = State()
    Range("D5").Formula = "=Attempt(" & i & ")"
    s = i & ":" & Range("D5").Text & Differences(before, State())
    P s
    Err.Clear
    Range("D5").ClearContents
End Sub

Public Function Values() As String
    On Error Resume Next
    Dim i As Long
    For i = 1 To 7
    Try i
    Next
    Values = Done()
End Function

Public Function Looks() As String
    On Error Resume Next
    Dim i As Long
    For i = 8 To 20
    Try i
    Next
    Looks = Done()
End Function

Public Function Selected() As String
    On Error Resume Next
    Dim i As Long
    For i = 21 To 23
    Try i
    Next
    Selected = Done()
End Function

Public Function Filled() As String
    On Error Resume Next
    Try 24
    Filled = Done()
End Function

Public Function Filtered() As String
    On Error Resume Next
    Try 25
    Filtered = Done()
End Function

Public Function Cleared() As String
    On Error Resume Next
    Dim i As Long
    For i = 26 To 31
    Try i
    Next
    Cleared = Done()
End Function

Public Function Copied() As String
    On Error Resume Next
    Try 32
    Try 33
    Copied = Done()
End Function

Public Function Deleted() As String
    On Error Resume Next
    Try 34
    Try 35
    Try 36
    Deleted = Done()
End Function

Public Function Inserted() As String
    On Error Resume Next
    Try 37
    Try 38
    Inserted = Done()
End Function

Public Function Merged() As String
    On Error Resume Next
    Try 39
    Range("H1:I1").UnMerge
    Try 40
    Try 41
    Merged = Done()
End Function

Public Function Sorted() As String
    On Error Resume Next
    Try 42
    Try 43
    Try 44
    Sorted = Done()
End Function

Public Function Ruled() As String
    On Error Resume Next
    Try 45
    Range("A1").Validation.Delete
    Try 46
    Range("A1").FormatConditions.Delete
    Try 47
    Ruled = Done()
End Function

Public Function Placed() As String
    On Error Resume Next
    Try 48
    Placed = Done()
End Function

Public Function Drawn() As String
    On Error Resume Next
    Try 49
    Try 50
    Drawn = Done()
End Function

Public Function Sheeted() As String
    On Error Resume Next
    Try 51
    Try 52
    Try 53
    Sheeted = Done()
End Function

Public Function SheetCopied() As String
    On Error Resume Next
    Try 54
    SheetCopied = Done()
End Function

Public Function SheetMoved() As String
    On Error Resume Next
    Try 55
    SheetMoved = Done()
End Function

Public Function BookAdded() As String
    On Error Resume Next
    Try 56
    BookAdded = Done()
End Function

Public Function Protected() As String
    On Error Resume Next
    Try 57
    Try 58
    ActiveSheet.ScrollArea = ""
    Try 59
    Try 60
    Protected = Done()
End Function

Public Function Named() As String
    On Error Resume Next
    Try 61
    Try 62
    Try 63
    Try 64
    Named = Done()
End Function

Public Function Windowed() As String
    On Error Resume Next
    Dim i As Long
    For i = 65 To 69
    Try i
    Next
    Windowed = Done()
End Function

Public Function Calculated() As String
    On Error Resume Next
    Dim i As Long
    For i = 70 To 74
    Try i
    Next
    Calculated = Done()
End Function

Public Function Applied() As String
    On Error Resume Next
    Dim i As Long
    For i = 75 To 78
    Try i
    Application.EnableEvents = True
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Next
    Application.Caption = ""
    Applied = Done()
End Function

Public Function Timed() As String
    On Error Resume Next
    Try 79
    Try 80
    Application.OnKey "{F5}"
    Timed = Done()
End Function

Public Function Paged() As String
    On Error Resume Next
    Try 81
    Try 82
    Try 83
    Paged = Done()
End Function

Public Function Titled() As String
    On Error Resume Next
    Try 84
    Try 85
    Try 86
    Try 87
    Titled = Done()
End Function

Public Function ClearedAll() As String
    On Error Resume Next
    Try 88
    Try 89
    Try 90
    Try 91
    ClearedAll = Done()
End Function

Public Function Sought() As String
    On Error Resume Next
    Try 92
    Sought = Done()
End Function

Public Function Summed() As String
    On Error Resume Next
    Try 93
    Try 94
    Summed = Done()
End Function

Public Function Rest() As String
    On Error Resume Next
    Try 95
    Try 97
    Try 98
    Try 99
    Try 100
    Rest = Done()
End Function

Public Function Rest2() As String
    On Error Resume Next
    Dim i As Long
    For i = 101 To 110
    Try i
    Next
    Rest2 = Done()
End Function
