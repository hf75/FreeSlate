' Inserting, deleting, copying with a destination, moving, clearing, filling, merging.
'== Questions
Option Explicit

Private Sub Numbers(ws As Worksheet, Optional address As String = "A1:D5")
    Dim c As Range, n As Long
    For Each c In ws.Range(address).Cells
        n = n + 1: c.Value = n
    Next
End Sub

Public Function Inserts() As String
    Dim ws As Worksheet, v As Variant
    On Error Resume Next
    Set ws = Fresh
    Numbers ws, "A1:C3"
    P ws.Range("B2").Insert: Er: P Held(ws.Range("A1:E5")): Er
    ws.Cells.Clear: Numbers ws, "A1:C3"
    P ws.Range("B2").Insert(xlShiftDown): Er: P Held(ws.Range("A1:E5")): Er
    ws.Cells.Clear: Numbers ws, "A1:C3"
    P ws.Range("B2").Insert(xlShiftToRight): Er: P Held(ws.Range("A1:E5")): Er
    ws.Cells.Clear: Numbers ws, "A1:C3"
    ws.Range("B1:C1").Insert: P Held(ws.Range("A1:E5")): Er
    ws.Cells.Clear: Numbers ws, "A1:C3"
    ws.Range("B1:B2").Insert: P Held(ws.Range("A1:E5")): Er
    ws.Cells.Clear: Numbers ws, "A1:C3"
    ws.Range("A1:B2").Insert: P Held(ws.Range("A1:E5")): Er
    ws.Cells.Clear: Numbers ws, "A1:C3"
    ws.Range("A1:B3").Insert: P Held(ws.Range("A1:E6")): Er
    ws.Cells.Clear: Numbers ws, "A1:C3"
    ws.Rows(2).Insert: P Held(ws.Range("A1:E5")): Er
    ws.Rows("1:2").Insert: P Held(ws.Range("A1:E6")): Er
    ws.Columns(2).Insert: P Held(ws.Range("A1:E6")): Er
    ws.Range("2:2").Insert xlShiftToRight: P Held(ws.Range("A1:E6")): Er
    ws.Cells.Clear: Numbers ws, "A1:C3"
    ws.Range("B2").EntireRow.Insert: P Held(ws.Range("A1:E5")): Er
    ws.Range("B2").EntireColumn.Insert: P Held(ws.Range("A1:E5")): Er
    ws.Cells.Clear: Numbers ws, "A1:C3"
    P ws.Range("B1,B3").Insert(xlShiftDown): Er: P Held(ws.Range("A1:E6")): Er
    ws.Cells.Clear: Numbers ws, "A1:C3"
    P ws.Range("1:1,3:3").Insert: Er: P Held(ws.Range("A1:E6")): Er
    ws.Cells.Clear: Numbers ws, "A1:C3"
    P ws.Range("A1:B1,B1:C1").Insert: Er: P Held(ws.Range("A1:E6")): Er
    ws.Cells.Clear: Numbers ws, "A1:C3"
    ws.Range("A1").Interior.Color = vbRed: ws.Range("A2").Interior.Color = vbBlue
    ws.Rows(2).Insert: P ws.Range("A2").Interior.Color: Er: P ws.Range("A3").Interior.Color: Er
    ws.Rows(2).Insert CopyOrigin:=xlFormatFromRightOrBelow: P ws.Range("A2").Interior.Color: Er
    ws.Rows(4).Insert CopyOrigin:=xlFormatFromRightOrBelow: P ws.Range("A4").Interior.Color: Er
    ws.Rows(1).Insert: P ws.Range("A1").Interior.Color: Er
    ws.Cells.Clear: ws.Range("A1048576").Value = 5
    P ws.Rows(1).Insert: Er
    P ws.Range("A1").Insert: Er
    P ws.Range("B1").Insert: Er
    P ws.Range("A1").Insert(99): Er
    ws.Range("A1048576").ClearContents
    ws.Range("B2:C3").Merge
    P ws.Range("B2").Insert(xlShiftDown): Er: P ws.Range("B3").MergeArea.Address: Er
    P ws.Range("A3").Insert(xlShiftToRight): Er: P ws.Range("C4").MergeArea.Address: Er
    Inserts = Done()
End Function

Public Function Deletes() As String
    Dim ws As Worksheet, r As Range, i As Long
    On Error Resume Next
    Set ws = Fresh
    Numbers ws
    P ws.Range("B2").Delete: Er: P Held(ws.Range("A1:D5")): Er
    ws.Cells.Clear: Numbers ws
    P ws.Range("B2").Delete(xlShiftToLeft): Er: P Held(ws.Range("A1:D5")): Er
    ws.Cells.Clear: Numbers ws
    P ws.Range("B2").Delete(xlShiftUp): Er: P Held(ws.Range("A1:D5")): Er
    ws.Cells.Clear: Numbers ws
    ws.Range("B2:C2").Delete: P Held(ws.Range("A1:D5")): Er
    ws.Cells.Clear: Numbers ws
    ws.Range("B2:B3").Delete: P Held(ws.Range("A1:D5")): Er
    ws.Cells.Clear: Numbers ws
    ws.Range("B2:C3").Delete: P Held(ws.Range("A1:D5")): Er
    ws.Cells.Clear: Numbers ws
    ws.Rows(2).Delete: P Held(ws.Range("A1:D5")): Er
    ws.Rows("1:2").Delete xlUp: P Held(ws.Range("A1:D5")): Er
    ws.Columns("B").Delete: P Held(ws.Range("A1:D5")): Er
    ws.Columns("A:B").Delete Shift:=xlToLeft: P Held(ws.Range("A1:D5")): Er
    ws.Cells.Clear: Numbers ws
    ws.Range("A1,A3,A5").EntireRow.Delete: P Held(ws.Range("A1:D5")): Er
    ws.Cells.Clear: Numbers ws
    ws.Range("A1,C3").Delete xlShiftUp: P Held(ws.Range("A1:D5")): Er
    ws.Cells.Clear: Numbers ws
    P ws.Range("A1:B2,B2:C3").Delete(xlShiftUp): Er: P Held(ws.Range("A1:D5")): Er
    ws.Cells.Clear: Numbers ws
    Set r = ws.Range("B2:B3"): ws.Rows(1).Delete: P r.Address: Er
    ws.Rows(1).Delete: P r.Address: Er
    ws.Rows("1:2").Delete: P r.Address: Er: P r.Row: Er: P r Is Nothing: Er
    ws.Cells.Clear: Numbers ws
    Set r = ws.Range("B2:C4"): ws.Rows(3).Insert: P r.Address: Er
    ws.Columns(1).Insert: P r.Address: Er
    ws.Rows(3).Delete: P r.Address: Er
    ws.Range("A1").Delete xlShiftUp: P r.Address: Er
    ws.Range("C1").Delete xlShiftUp: P r.Address: Er
    r.Cut ws.Range("H9"): P r.Address: Er
    ws.Cells.Clear: Numbers ws
    For i = 5 To 1 Step -1
        If ws.Cells(i, 1).Value Mod 2 = 1 Then ws.Rows(i).Delete
    Next
    P Held(ws.Range("A1:D5")): Er
    ws.Range("A1:A3").FormulaArray = "=ROW(1:3)"
    P ws.Rows(2).Delete: Er
    P ws.Range("A1:A3").Delete(xlShiftToLeft): Er
    P ws.Range("B1").Delete(99): Er
    Deletes = Done()
End Function

Public Function Copies() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh
    Numbers ws, "A1:B2": ws.Range("C1").Formula = "=A1+$A$1": ws.Range("A1").Font.Bold = True: ws.Range("A2").NumberFormat = "0.00"
    P ws.Range("A1:C2").Copy(ws.Range("E5")): Er: P Held(ws.Range("E5:G6")): Er: P ws.Range("E5").Font.Bold: Er: P ws.Range("E6").NumberFormat: Er
    ws.Range("A1").Copy ws.Range("E10:F12"): P Held(ws.Range("E9:G13")): Er
    ws.Range("A1:B1").Copy ws.Range("I1:L3"): P Held(ws.Range("I1:L3")): Er
    ws.Range("A1:B1").Copy ws.Range("I5:K6"): P Held(ws.Range("I5:L7")): Er
    ws.Range("A1:A2").Copy Destination:=ws.Range("N1,N5"): P Held(ws.Range("N1:N7")): Er
    P ws.Range("A1,B2").Copy(ws.Range("P1")): Er: P Held(ws.Range("P1:Q3")): Er
    P ws.Range("A1:A2,C1:C2").Copy(ws.Range("R1")): Er: P Held(ws.Range("R1:T3")): Er
    P ws.Range("A1:B1,A2:B2").Copy(ws.Range("V1")): Er: P Held(ws.Range("V1:X3")): Er
    ws.Range("C1").Copy ThisWorkbook.Worksheets("Sheet1").Range("C1")
    P ThisWorkbook.Worksheets("Sheet1").Range("C1").Formula: Er: ThisWorkbook.Worksheets("Sheet1").Range("C1").Clear
    P Application.CutCopyMode: Er
    P ws.Range("A1").Copy("E5"): Er
    P ws.Range("A1").Cut(ws.Range("A20")): Er: P Held(ws.Range("A1:C2")): Er: P ws.Range("A20").Value: Er: P ws.Range("A1").Font.Bold: Er
    P ws.Range("C1").Formula: Er
    ws.Range("A20").Cut ws.Range("A1"): P ws.Range("C1").Formula: Er
    P ws.Range("A1:B2").Cut(ws.Range("A30:C31")): Er: P Held(ws.Range("A30:C31")): Er
    P ws.Range("A1:B2").Cut(ws.Range("A30:B31")): Er: P Held(ws.Range("A30:C31")): Er
    P ws.Range("A30,B31").Cut(ws.Range("A1")): Er
    P ws.Range("A30:B31").Cut(ws.Range("B31")): Er: P Held(ws.Range("A30:C32")): Er
    ws.Rows(31).Copy ws.Rows(40): P Held(ws.Range("A40:C40")): Er
    ws.Rows(31).Copy ws.Range("A41"): P Held(ws.Range("A41:C41")): Er
    P ws.Rows(31).Copy(ws.Range("B42")): Er
    ws.Columns(2).Copy ws.Columns(9): P Held(ws.Range("I31:I32")): Er
    ws.Range("B31").Value = ws.Range("C31").Value: P Held(ws.Range("B31:C31")): Er
    ws.Range("A1:A3").Value = 3: ws.Range("B1").Formula = "=SUM(A1:A3)": ws.Range("B1:B1").Copy ws.Range("C1:D2"): P Held(ws.Range("B1:D2")): Er
    Copies = Done()
End Function

Public Function Clears() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("B2")
    r.Value = 5: r.NumberFormat = "0.00": r.Font.Bold = True: r.AddComment "note": ws.Hyperlinks.Add r, "https://example.org/": r.Validation.Add xlValidateWholeNumber, , xlBetween, 1, 5: r.FormatConditions.Add xlCellValue, xlGreater, "=5"
    P r.Value & " " & r.NumberFormat & " " & r.Font.Bold & " " & (r.Comment Is Nothing) & " " & r.Hyperlinks.Count & " " & r.FormatConditions.Count: Er: P r.Font.Underline: Er: P r.Style.Name: Er
    P r.ClearContents: Er
    P Show(r.Value) & " " & r.NumberFormat & " " & r.Font.Bold & " " & (r.Comment Is Nothing) & " " & r.Hyperlinks.Count & " " & r.FormatConditions.Count: Er
    r.ClearComments: Note
    P Show(r.Value) & " " & r.NumberFormat & " " & r.Font.Bold & " " & (r.Comment Is Nothing) & " " & r.Hyperlinks.Count & " " & r.FormatConditions.Count: Er
    r.Value = 5: P r.ClearFormats: Er
    P Show(r.Value) & " " & r.NumberFormat & " " & r.Font.Bold & " " & r.Hyperlinks.Count & " " & r.FormatConditions.Count: Er: P r.Validation.Type: Er: P r.Font.Underline: Er
    r.ClearHyperlinks: Note: P r.Hyperlinks.Count: Er
    P r.ClearNotes: Er
    P r.ClearOutline: Er
    P r.Clear: Er: P Show(r.Value): Er: P r.Validation.Type: Er
    ws.Range("A5:C5").Value = 5: ws.Range("A5,C5").ClearContents: P Held(ws.Range("A5:C5")): Er
    ws.Range("D1:E2").Merge: ws.Range("D1").Value = 5: P ws.Range("D1").ClearContents: Er: P ws.Range("D1:E2").ClearContents: Er: P Show(ws.Range("D1").Value): Er
    ws.Range("D1").Clear: P ws.Range("D1").MergeCells: Er
    ws.Range("A5:C5").Value = 5: ws.Range("A5:C5").Value = "": P Held(ws.Range("A5:C5")): Er
    ws.Range("A5:C5").Value = 5: ws.Range("A5:C5") = Empty: P Held(ws.Range("A5:C5")): Er
    ws.Protect: P ws.Range("A1").ClearContents: Er: P ws.Range("A1").Clear: Er: ws.Unprotect
    Clears = Done()
End Function

Public Function Fills() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = 1: ws.Range("B1").Formula = "=A1*2": ws.Range("C1").Value = "x1": ws.Range("A1").Font.Bold = True
    P ws.Range("A1:C4").FillDown: Er: P Held(ws.Range("A1:C5")): Er: P ws.Range("A4").Font.Bold: Er
    ws.Range("A3").Value = 9: ws.Range("A3:B5").FillUp: P Held(ws.Range("A1:C5")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 5: ws.Range("A2").Formula = "=A1": P ws.Range("A1:D2").FillRight: Er: P Held(ws.Range("A1:E2")): Er
    ws.Range("D1").Value = 7: P ws.Range("A1:D1").FillLeft: Er: P Held(ws.Range("A1:E2")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 3: P ws.Range("A2").FillDown: Er: P Held(ws.Range("A1:A3")): Er
    P ws.Range("B1").FillRight: Er: P Held(ws.Range("A1:C1")): Er
    P ws.Range("A1").FillDown: Er: P ws.Range("A1").FillRight: Er
    P ws.Range("A9:A10").FillUp: Er
    ws.Cells.Clear: ws.Range("A1").Value = 3: ws.Range("C1").Value = 4: P ws.Range("A1:A3,C1:C3").FillDown: Er: P Held(ws.Range("A1:C3")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 1: ws.Range("A2").Value = 2: ws.Range("A1:A5").FillDown: P Held(ws.Range("A1:A5")): Er
    Fills = Done()
End Function

Private Sub Fl(ws As Worksheet, a As Variant, b As Variant, Optional kind As Variant, Optional across As Boolean = False)
    Dim s As Range, d As Range
    On Error Resume Next
    ws.Cells.Clear
    ws.Range("A1").Value = a
    Set s = ws.Range("A1"): Set d = IIf(across, ws.Range("A1:F1"), ws.Range("A1:A6"))
    If Not IsEmpty(b) Then
        If across Then ws.Range("B1").Value = b: Set s = ws.Range("A1:B1") Else ws.Range("A2").Value = b: Set s = ws.Range("A1:A2")
    End If
    If IsMissing(kind) Then P s.AutoFill(d): Er: Er Else P s.AutoFill(d, kind): Er
    P Held(d) & " " & d.Cells(6).NumberFormat: Er
End Sub

Public Function Auto_Fills() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    Fl ws, 1, Empty: Fl ws, 1, 2: Fl ws, 1, 3: Fl ws, 5, Empty, xlFillSeries: Fl ws, 5, Empty, xlFillCopy: Fl ws, 1, 2, xlFillCopy: Fl ws, 1, 2, xlFillFormats: Fl ws, 1, 2, xlFillValues
    Fl ws, #1/30/2003#, Empty: Fl ws, #1/31/2003#, Empty, xlFillMonths: Fl ws, #1/30/2003#, Empty, xlFillWeekdays: Fl ws, #1/30/2003#, Empty, xlFillYears: Fl ws, #1/30/2003#, Empty, xlFillDays: Fl ws, #1/30/2003#, Empty, xlFillCopy
    Fl ws, "Mon", Empty: Fl ws, "Montag", Empty: Fl ws, "Monday", Empty: Fl ws, "Jan", Empty: Fl ws, "Januar", Empty: Fl ws, "January", Empty: Fl ws, "Item 1", Empty: Fl ws, "Item 1", "Item 3": Fl ws, "text", Empty: Fl ws, "Q1", Empty: Fl ws, "1st", Empty: Fl ws, "x9y", Empty: Fl ws, "9x", Empty
    Fl ws, 2, 4, xlGrowthTrend: Fl ws, 2, 4, xlLinearTrend: Fl ws, 2, 4, xlFillDefault: Fl ws, 1, 2, , True: Fl ws, "=B1", Empty: Fl ws, "=$B1+1", Empty, , True: Fl ws, True, Empty: Fl ws, 0.5, Empty: Fl ws, 1.5, 2: Fl ws, #4:00:00 AM#, Empty: Fl ws, "a", 1: Fl ws, 1, "a"
    ws.Cells.Clear: ws.Range("A1").Value = 1: ws.Range("A2").Value = 2
    P ws.Range("A1:A2").AutoFill(ws.Range("A3:A5")): Er
    P ws.Range("A1:A2").AutoFill(ws.Range("A1:B5")): Er
    P ws.Range("A1:A2").AutoFill(ws.Range("A1:A2")): Er
    P ws.Range("A1:A2").AutoFill(ws.Range("B1:B5")): Er
    P Held(ws.Range("A1:B5")): Er
    ws.Cells.Clear: ws.Range("A5").Value = 5: ws.Range("A6").Value = 6: P ws.Range("A5:A6").AutoFill(ws.Range("A1:A6")): Er: P Held(ws.Range("A1:A7")): Er
    ws.Cells.Clear: ws.Range("D1").Value = 5: P ws.Range("D1").AutoFill(ws.Range("A1:D1"), xlFillSeries): Er: P Held(ws.Range("A1:E1")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 1: ws.Range("B1").Value = "x": P ws.Range("A1:B1").AutoFill(ws.Range("A1:B4")): Er: P Held(ws.Range("A1:B4")): Er
    ws.Range("A1:B2").Select: Selection.AutoFill Destination:=Range("A1:B3"), Type:=xlFillDefault: P Held(ws.Range("A1:B4")): Er: P Selection.Address: Er
    Auto_Fills = Done()
End Function

Public Function Series_() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = 1: P ws.Range("A1:A5").DataSeries: Er: P Held(ws.Range("A1:A6")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 1: ws.Range("A1:A5").DataSeries Step:=2: P Held(ws.Range("A1:A6")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 1: ws.Range("A1:A5").DataSeries Rowcol:=xlColumns, Type:=xlGrowth, Step:=3, Stop:=30: P Held(ws.Range("A1:A6")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 1: ws.Range("A1").DataSeries Rowcol:=xlColumns, Type:=xlLinear, Step:=1, Stop:=4: P Held(ws.Range("A1:A6")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 1: ws.Range("A1").DataSeries Rowcol:=xlRows, Type:=xlLinear, Step:=1, Stop:=4: P Held(ws.Range("A1:F2")): Er
    ws.Cells.Clear: ws.Range("A1").Value = #1/31/2003#: ws.Range("A1:A4").DataSeries Type:=xlChronological, Date:=xlMonth, Step:=1: P Held(ws.Range("A1:A5")): Er
    ws.Cells.Clear: ws.Range("A1").Value = #1/31/2003#: ws.Range("A1:A4").DataSeries Type:=xlChronological, Date:=xlWeekday, Step:=1: P Held(ws.Range("A1:A5")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 1: ws.Range("A2").Value = 3: ws.Range("A1:A5").DataSeries Trend:=True: P Held(ws.Range("A1:A6")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 1: ws.Range("A2").Value = 3: ws.Range("A1:A5").DataSeries Type:=xlDataSeriesLinear, Trend:=True: P Held(ws.Range("A1:A6")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 1: ws.Range("B1").Value = 5: ws.Range("A1:B3").DataSeries: P Held(ws.Range("A1:C4")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 1: ws.Range("A2").Value = 5: ws.Range("A1:C2").DataSeries: P Held(ws.Range("A1:C4")): Er
    ws.Cells.Clear: ws.Range("A1").Value = "Mon": ws.Range("A1:A4").DataSeries Type:=xlAutoFill: P Held(ws.Range("A1:A5")): Er
    ws.Cells.Clear: ws.Range("A1").Value = 1: P ws.Range("A1").DataSeries(xlColumns, xlLinear, , 1): Er: P Held(ws.Range("A1:A6")): Er
    Series_ = Done()
End Function

Public Function Merges() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh
    Numbers ws
    P ws.Range("A1").MergeCells: Er
    ws.Range("B2:C3").Merge: Note
    P Held(ws.Range("A1:D4")): Er
    P ws.Range("B2").MergeCells: Er: P ws.Range("C3").MergeCells: Er: P ws.Range("A1:D4").MergeCells: Er: P ws.Range("B2:C3").MergeCells: Er
    P ws.Range("C3").MergeArea.Address: Er: P ws.Range("A1").MergeArea.Address: Er: P ws.Range("B2:C3").MergeArea.Address: Er: P ws.Range("A1:D4").MergeArea.Address: Er
    P ws.Range("B2").MergeArea.Count: Er: P ws.Range("B2").MergeArea.Rows.Count: Er
    ws.Range("B2").Select: P Selection.Address: Er: P ActiveCell.Address: Er
    ws.Range("C3").Select: P Selection.Address: Er: P ActiveCell.Address: Er
    ws.Range("A2:B2").Select: P Selection.Address: Er
    ws.Range("C3").UnMerge: Note: P ws.Range("B2").MergeCells: Er: P Held(ws.Range("B2:C3")): Er
    ws.Range("A1:C3").Merge True: P ws.Range("A1").MergeArea.Address & ws.Range("B2").MergeArea.Address & ws.Range("C3").MergeArea.Address: Er: P Held(ws.Range("A1:C3")): Er
    ws.Range("A1:C3").MergeCells = True: P ws.Range("B2").MergeArea.Address: Er
    ws.Range("A1").MergeCells = False: P ws.Range("B2").MergeArea.Address: Er
    ws.Range("A1:B2").Merge: ws.Range("B2:C3").Merge: Note: P ws.Range("B2").MergeArea.Address: Er
    ws.Range("A1").HorizontalAlignment = xlCenter: P ws.Range("A1").HorizontalAlignment: Er
    P ws.Range("A1:B2").Address: Er: P ws.Range("A1").Offset(1).Address: Er: P ws.Range("A1").Offset(, 1).Address: Er: P ws.Range("A1").Resize(2, 1).Address: Er
    P ws.Range("A1").End(xlDown).Address: Er: P ws.Range("A1").Cells(1, 2).Address: Er
    ws.Range("F1:F1").Merge: Note: P ws.Range("F1").MergeCells: Er
    ws.Range("H1:H2,J1:J2").Merge: Note: P ws.Range("H1").MergeArea.Address & ws.Range("J2").MergeArea.Address: Er
    ws.Cells.UnMerge: P ws.Cells.MergeCells: Er
    P ws.Range("L1:L3").MergeCells: Er
    Merges = Done()
End Function

Public Function Texts_To_Columns() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = "a,b,c": ws.Range("A2").Value = "1;2 3": ws.Range("A3").Value = "x" & vbTab & "y"
    P ws.Range("A1:A3").TextToColumns(Destination:=ws.Range("C1"), DataType:=xlDelimited, Comma:=True): Er: P Held(ws.Range("C1:F3")): Er
    ws.Range("C1:F3").Clear: ws.Range("A1:A3").TextToColumns ws.Range("C1"), xlDelimited, xlDoubleQuote, False, True, True, True, True: P Held(ws.Range("C1:F3")): Er
    ws.Range("C1:F3").Clear: ws.Range("A1:A3").TextToColumns ws.Range("C1"), xlDelimited, , , False, False, False, False, True, "b": P Held(ws.Range("C1:F3")): Er
    ws.Range("A5").Value = "1.5|2003-01-02|007": ws.Range("A5").TextToColumns ws.Range("C5"), xlDelimited, Other:=True, OtherChar:="|", FieldInfo:=Array(Array(1, 1), Array(2, 2), Array(3, 2)): P Held(ws.Range("C5:F5")): Er
    ws.Range("A6").Value = "31.12.2003|12/31/2003|5": ws.Range("A6").TextToColumns ws.Range("C6"), xlDelimited, Other:=True, OtherChar:="|", FieldInfo:=Array(Array(1, xlDMYFormat), Array(2, xlMDYFormat), Array(3, xlSkipColumn)): P Held(ws.Range("C6:F6")): Er
    ws.Range("A7").Value = "abcdefgh": ws.Range("A7").TextToColumns ws.Range("C7"), xlFixedWidth, FieldInfo:=Array(Array(0, 1), Array(3, 1), Array(5, 9)): P Held(ws.Range("C7:F7")): Er
    ws.Range("A8").Value = "1.234,5": ws.Range("A8").TextToColumns ws.Range("C8"), xlDelimited, DecimalSeparator:=",", ThousandsSeparator:=".": P Held(ws.Range("C8:F8")): Er
    ws.Range("A9").Value = "5-": ws.Range("A9").TextToColumns ws.Range("C9"), xlDelimited, TrailingMinusNumbers:=True: P Held(ws.Range("C9:F9")): Er
    ws.Range("A10").Value = """a,b"",c": ws.Range("A10").TextToColumns ws.Range("C10"), xlDelimited, xlTextQualifierDoubleQuote, Comma:=True: P Held(ws.Range("C10:F10")): Er
    P ws.Range("A1:B3").TextToColumns(ws.Range("C1"), xlDelimited, Comma:=True): Er
    P ws.Range("Z1").TextToColumns(ws.Range("C1"), xlDelimited, Comma:=True): Er
    ws.Range("H1").Value = "p,q": ws.Range("H1").TextToColumns DataType:=xlDelimited, Comma:=True: P Held(ws.Range("H1:I1")): Er
    ws.Range("K1").Value = "ab cd": P ws.Range("K1").Parse("[ab][ cd]", ws.Range("L1")): Er: P Held(ws.Range("K1:N1")): Er
    Texts_To_Columns = Done()
End Function

Public Function Duplicates() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("A1:B6")
    r.Value = ws.Evaluate("{""k"",""v"";1,""a"";1,""b"";2,""a"";1,""A"";""1"",""a""}")
    r.RemoveDuplicates 1: Note: P Held(r): Er
    r.Value = ws.Evaluate("{""k"",""v"";1,""a"";1,""b"";2,""a"";1,""A"";""1"",""a""}")
    r.RemoveDuplicates Columns:=Array(1, 2), Header:=xlYes: P Held(r): Er
    r.Value = ws.Evaluate("{""k"",""v"";1,""a"";1,""b"";2,""a"";1,""A"";""1"",""a""}")
    r.RemoveDuplicates Columns:=2, Header:=xlNo: P Held(r): Er
    r.Value = ws.Evaluate("{""k"",""v"";1,""a"";1,""b"";2,""a"";1,""A"";""1"",""a""}")
    r.RemoveDuplicates: P Held(r): Er
    r.Value = ws.Evaluate("{""k"",""v"";1,""a"";1,""a"";2,""a"";1,""A"";""1"",""a""}")
    r.RemoveDuplicates Header:=xlYes: P Held(r): Er
    r.RemoveDuplicates 3: Note
    r.RemoveDuplicates Array(1, 3): Note
    ws.Range("A1:A2,C1:C2").RemoveDuplicates 1: Note
    ws.Range("Z1:Z3").RemoveDuplicates 1: Note
    Duplicates = Done()
End Function

Public Function Other_Commands() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = 3: ws.Range("B1").Formula = "=A1*A1+1"
    P ws.Range("B1").GoalSeek(17, ws.Range("A1")): Er: P Round(ws.Range("A1").Value, 3): Er: P Round(ws.Range("B1").Value, 2): Er
    P ws.Range("B1").GoalSeek(-5, ws.Range("A1")): Er
    P ws.Range("A1").GoalSeek(5, ws.Range("A1")): Er
    P ws.Range("B1").GoalSeek(5, ws.Range("B1")): Er
    ws.Cells.Clear: ws.Range("A1").Formula = "=B9*2": ws.Range("A2:A4").Value = ws.Evaluate("{1;2;3}"): ws.Range("B1").Formula = "=B9*3"
    P ws.Range("A1:B4").Table(, ws.Range("B9")): Er: P Held(ws.Range("A1:B4")): Er: P ws.Range("B2").Value: Er: P ws.Range("B3").HasArray: Er: P ws.Range("B3").CurrentArray.Address: Er
    ws.Cells.Clear: ws.Range("A1").Value = "The quick brown fox jumps over the lazy dog and runs away": P ws.Range("A1:A8").Justify: Er: P ws.Range("A2").Value = "": Er
    ws.Cells.Clear: ws.Range("A1").Value = 2: ws.Range("B1").Value = 3: ws.Range("D1:E1").Value = 10
    P ws.Range("A5").Consolidate(Array("Data!R1C1:R1C2", "Data!R1C4:R1C5"), xlSum): Er: P Held(ws.Range("A5:B5")): Er
    P ws.Range("A6").Consolidate(Array("Data!R1C1:R1C2", "Data!R1C4:R1C5"), xlAverage, False, False, False): Er: P Held(ws.Range("A6:B6")): Er
    ws.Cells.Clear
    ws.Range("A1:A2").Value = ws.Evaluate("{""Smith John"";""Miller Ann""}"): ws.Range("B1").Value = "John"
    ws.Range("B1:B2").FlashFill: Note: P Held(ws.Range("A1:B2")): Er
    P ws.Range("A1").AutoComplete("Sm"): Er: P ws.Range("A3").AutoComplete("Sm"): Er: P ws.Range("A3").AutoComplete("M"): Er: P ws.Range("A3").AutoComplete("x"): Er
    Other_Commands = Done()
End Function
