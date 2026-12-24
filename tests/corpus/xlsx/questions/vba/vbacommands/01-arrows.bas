' The arrows of the auditing toolbar: what each click adds, how arrows are numbered, errors, other sheets, and what takes arrows away. What there is of
' them is found out by NavigateArrow from every cell, which gives the cell itself where an arrow of the number is missing.
Option Explicit

' Every arrow of some cells: ">" to a dependent, "<" to a precedent, with its number.
Private Function Arrows(ws As Worksheet, where As String) As String
    Dim c As Range, r As Range, d As Long, n As Long, s As String
    On Error Resume Next
    For Each c In ws.Range(where).Cells
        For d = 0 To 1
            For n = 1 To 9
                Set r = Nothing
                ws.Activate
                Set r = c.NavigateArrow(d = 1, n, 1)
                If Err.Number <> 0 Then
                    s = s & " " & At(c) & IIf(d = 1, "<", ">") & n & "!" & Err.Number
                    Err.Clear
                    Exit For
                End If
                If r Is Nothing Then Exit For
                If r.Worksheet.Name = c.Worksheet.Name And r.Address = c.Address Then Exit For
                s = s & " " & At(c) & IIf(d = 1, "<", ">") & n & IIf(r.Worksheet.Name = ws.Name, "", r.Worksheet.Name & "!") & At(r)
            Next
        Next
    Next
    ws.Activate
    Arrows = Mid(s, 2)
End Function

Private Function Net() As Worksheet
    Dim ws As Worksheet, other As Worksheet, n As Name
    On Error Resume Next
    For Each n In ThisWorkbook.Names: n.Delete: Next
    Set ws = Fresh
    Set other = ThisWorkbook.Worksheets.Add(After:=ws)
    other.Name = "Other"
    other.Range("A1").Value = 10: other.Range("B2").Value = 20: other.Range("C1:C2").Value = 5
    ws.Activate
    ws.Range("A1").Value = 1: ws.Range("A2").Value = 2: ws.Range("A3").Value = 3
    ws.Range("B1").Formula = "=A1*2": ws.Range("B2").Formula = "=A2+B1": ws.Range("B3").Formula = "=SUM(A1:A3)"
    ws.Range("C1").Formula = "=B1+B2": ws.Range("C2").Formula = "=SUM(B1:B3)+A1+A1+A2": ws.Range("C3").Formula = "=Other!A1+Other!B2+B3+SUM(Other!C1:C2)"
    ws.Range("D1").Formula = "=C1+C2+C3"
    other.Range("E5").Formula = "=Data!A1*2": other.Range("E6").Formula = "=Data!A1+A1"
    Err.Clear
    Set Net = ws
End Function

Public Function Levels_Of_Precedents() As String
    Dim ws As Worksheet, i As Long
    On Error Resume Next
    Set ws = Net
    P Arrows(ws, "A1:D3")
    For i = 1 To 5
        P ws.Range("D1").ShowPrecedents: Er: P Arrows(ws, "A1:D3")
    Next
    For i = 1 To 5
        P ws.Range("D1").ShowPrecedents(True): Er: P Arrows(ws, "A1:D3")
    Next
    Levels_Of_Precedents = Done()
End Function

Public Function Levels_Of_Dependents() As String
    Dim ws As Worksheet, i As Long
    On Error Resume Next
    Set ws = Net
    For i = 1 To 5
        P ws.Range("A1").ShowDependents: Er: P Arrows(ws, "A1:D3")
    Next
    For i = 1 To 5
        P ws.Range("A1").ShowDependents(True): Er: P Arrows(ws, "A1:D3")
    Next
    Levels_Of_Dependents = Done()
End Function

Public Function Both_Ways() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Net
    ws.Range("C1").ShowPrecedents: Er: ws.Range("C1").ShowDependents: Er: P Arrows(ws, "A1:D3")
    ws.Range("B2").ShowPrecedents: Er: P Arrows(ws, "A1:D3")
    ws.Range("C1").ShowPrecedents: Er: P Arrows(ws, "A1:D3")
    ws.Range("C1").ShowPrecedents True: Er: P Arrows(ws, "A1:D3")
    ws.Range("C1").ShowDependents True: Er: P Arrows(ws, "A1:D3")
    ws.Range("B2").ShowPrecedents True: Er: P Arrows(ws, "A1:D3")
    ws.Range("D1").ShowPrecedents: Er: ws.Range("A1").ShowDependents: Er: P Arrows(ws, "A1:D3")
    ws.ClearArrows: Er: P Arrows(ws, "A1:D3")
    Both_Ways = Done()
End Function

Public Function Other_Sheets() As String
    Dim ws As Worksheet, i As Long, j As Long, r As Range
    On Error Resume Next
    Set ws = Net
    ws.Range("C3").ShowPrecedents: Er
    For i = 1 To 5
        For j = 1 To 4
            Set r = Nothing: ws.Activate
            Set r = ws.Range("C3").NavigateArrow(True, i, j): Er
            If Not r Is Nothing Then P i & " " & j & " " & r.Worksheet.Name & " " & At(r) & " " & ActiveSheet.Name & " " & At(Selection)
        Next
    Next
    ws.Activate
    ws.ClearArrows
    ws.Range("A1").ShowDependents: Er
    For i = 1 To 6
        For j = 1 To 3
            Set r = Nothing: ws.Activate
            Set r = ws.Range("A1").NavigateArrow(False, i, j): Er
            If Not r Is Nothing Then P i & " " & j & " " & r.Worksheet.Name & " " & At(r)
        Next
    Next
    Set r = Nothing: Set r = ws.Range("A1").NavigateArrow(False, 1): Er: P At(r)
    Set r = Nothing: Set r = ws.Range("A1").NavigateArrow(): Er: P At(r)
    Set r = Nothing: Set r = ws.Range("A1").NavigateArrow(False): Er: P At(r)
    Set r = Nothing: Set r = ws.Range("A1").NavigateArrow(False, 0, 1): Er: P At(r)
    Set r = Nothing: Set r = ws.Range("A1").NavigateArrow(False, -1, 1): Er: P At(r)
    Set r = Nothing: Set r = ws.Range("A1").NavigateArrow(False, 99, 1): Er: P At(r)
    Set r = Nothing: Set r = ws.Range("A1").NavigateArrow(True, 1, 1): Er: P At(r)
    Other_Sheets = Done()
End Function

Public Function Errors_Traced() As String
    Dim ws As Worksheet, i As Long
    On Error Resume Next
    Set ws = Net
    ws.Range("A5").Value = 0: ws.Range("B5").Formula = "=1/A5": ws.Range("C5").Formula = "=B5+A1": ws.Range("D5").Formula = "=C5+B1+A2": ws.Range("E5").Formula = "=D5*2"
    P At(ws.Range("D5").ShowErrors): Er: P Arrows(ws, "A1:E6")
    P At(ws.Range("D5").ShowErrors): Er: P Arrows(ws, "A1:E6")
    ws.ClearArrows
    P At(ws.Range("B5").ShowErrors): Er: P Arrows(ws, "A1:E6")
    ws.ClearArrows
    P At(ws.Range("A1").ShowErrors): Er: P Arrows(ws, "A1:E6")
    P At(ws.Range("D1").ShowErrors): Er: P Arrows(ws, "A1:E6")
    ws.ClearArrows
    ws.Range("A7").Formula = "=NA()": ws.Range("B7").Formula = "=1/0": ws.Range("C7").Formula = "=A7+B7": ws.Range("D7").Formula = "=SUM(A7:C7)": ws.Range("E7").Formula = "=IFERROR(D7,1)+B7"
    P At(ws.Range("C7").ShowErrors): Er: P Arrows(ws, "A5:E7")
    ws.ClearArrows
    P At(ws.Range("D7").ShowErrors): Er: P Arrows(ws, "A5:E7")
    ws.ClearArrows
    P At(ws.Range("E7").ShowErrors): Er: P Arrows(ws, "A5:E7")
    ws.ClearArrows
    ws.Range("A9").Formula = "=Other!G1+1": ThisWorkbook.Worksheets("Other").Range("G1").Formula = "=1/0"
    P At(ws.Range("A9").ShowErrors): Er: P Arrows(ws, "A8:B9")
    ws.Range("D5").ShowPrecedents: Er: P Arrows(ws, "A1:E6")
    Errors_Traced = Done()
End Function

Public Function Kinds_Of_References() As String
    Dim ws As Worksheet, f As Variant
    On Error Resume Next
    Set ws = Net
    ThisWorkbook.Names.Add "Total", "=Data!$A$1:$A$2"
    ThisWorkbook.Names.Add "Far", "=Other!$A$1"
    ThisWorkbook.Names.Add "Sum_of", "=Data!$A$1+Data!$A$3"
    For Each f In Array("=SUM(A:A)", "=SUM(Total)", "=SUM(A1:A2,B2:B3)", "=SUM((A1:A2,B2:B3))", "=SUM(A1:B2 B2:C3)", "=Far+1", "=Sum_of", "=A1+Data!A2", "=SUM(A3:A1)", "=OFFSET(A1,1,0)", "=INDIRECT(""A2"")", "=INDEX(A1:B3,2,1)", _
        "=A2+A1+B1", "=B1+A1+A2", "=SUM(A1:A3)+A2", "=A2+SUM(A1:A3)", "=G9", "=F9+F9", "=IF(FALSE,A1,A2)", "=1+2", "=ROW()", "=LET(x,A1,x+A2)", "=SUM(Data:Other!A1)", "=A1#", "=SUM(2:3)")
        ws.ClearArrows
        ws.Range("F1").ClearContents
        ws.Range("F1").Formula = f: Er
        P f
        P ws.Range("F1").ShowPrecedents: Er
        P Arrows(ws, "F1:F3")
    Next
    ws.ClearArrows
    ws.Range("F1").ClearContents
    ws.Range("F5").Formula2 = "=A1:A3*2": Er
    ws.Range("G5").Formula2 = "=SUM(F5#)": Er
    ws.Range("G5").ShowPrecedents: Er: P Arrows(ws, "F5:G7")
    ws.Range("F6").ShowPrecedents: Er: P Arrows(ws, "F5:G7")
    ws.ClearArrows
    ws.Range("F5").ShowDependents: Er: P Arrows(ws, "F5:G7")
    ws.ClearArrows
    ws.Range("F6").ShowDependents: Er: P Arrows(ws, "F5:G7")
    Kinds_Of_References = Done()
End Function

Public Function Cells_Asked() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Net
    P ws.Range("A1").ShowPrecedents: Er: P Arrows(ws, "A1:D3")
    P ws.Range("J9").ShowPrecedents: Er: P ws.Range("J9").ShowDependents: Er
    P ws.Range("C1:C2").ShowPrecedents: Er: P Arrows(ws, "A1:D3"): ws.ClearArrows
    P ws.Range("C1,C2").ShowPrecedents: Er: P Arrows(ws, "A1:D3"): ws.ClearArrows
    P ws.Range("A1:A2").ShowDependents: Er: P Arrows(ws, "A1:D3"): ws.ClearArrows
    P At(ws.Range("C1:C2").ShowErrors): Er
    ws.Range("D1").Select
    P ws.Range("C1").ShowPrecedents: Er: P At(Selection): P At(ActiveCell)
    P At(ws.Range("C1").NavigateArrow(True, 1, 1)): Er: P At(Selection): P At(ActiveCell)
    P At(ws.Range("C1").NavigateArrow(True, 2, 1)): Er: P At(Selection)
    P At(ws.Range("C1").NavigateArrow(True, 3, 1)): Er: P At(Selection)
    P At(ws.Range("B1:C1").NavigateArrow(True, 1, 1)): Er: P At(Selection)
    ws.ClearArrows
    ws.Protect
    P ws.Range("C1").ShowPrecedents: Er: P ws.Range("A1").ShowDependents: Er: P At(ws.Range("C1").ShowErrors): Er: ws.ClearArrows: Er
    P Arrows(ws, "A1:D3")
    ws.Unprotect
    ws.Protect DrawingObjects:=False
    P ws.Range("C1").ShowPrecedents: Er: P Arrows(ws, "A1:D3")
    ws.Unprotect
    P ThisWorkbook.Worksheets("Other").Range("E5").ShowPrecedents: Er
    P ThisWorkbook.Worksheets("Other").Range("A1").ShowDependents: Er
    P Arrows(ThisWorkbook.Worksheets("Other"), "A1:E6")
    Cells_Asked = Done()
End Function

Public Function What_Takes_Arrows_Away() As String
    Dim ws As Worksheet, i As Long
    On Error Resume Next
    For i = 1 To 30
        Set ws = Net
        ws.Range("D1").ShowPrecedents: ws.Range("D1").ShowPrecedents: Note
        Select Case i
            Case 1: ws.Range("A1").Value = 7
            Case 2: ws.Range("H9").Value = 7
            Case 3: ws.Range("H9").Formula = "=1+1"
            Case 4: ws.Range("D1").Formula = "=C1+C2+C3"
            Case 5: ws.Range("D1").Formula = "=C1"
            Case 6: ws.Range("C1").Formula = "=B1"
            Case 7: ws.Range("C1").Value = 5
            Case 8: ws.Range("D1").ClearContents
            Case 9: ws.Rows(20).Insert
            Case 10: ws.Rows(1).Insert
            Case 11: ws.Columns(2).Insert
            Case 12: ws.Columns(9).Insert
            Case 13: ws.Rows(20).Delete
            Case 14: ws.Rows(3).Delete
            Case 15: ws.Range("H9").Font.Bold = True
            Case 16: ws.Range("D1").Interior.Color = vbRed
            Case 17: ws.Rows(1).RowHeight = 40
            Case 18: ws.Rows(2).Hidden = True
            Case 19: ws.Calculate
            Case 20: ws.Range("A9").Value = 3: ws.Range("A9").Cut ws.Range("A10")
            Case 21: ws.Range("D1").Cut ws.Range("D5")
            Case 22: ws.Range("A9").Copy ws.Range("A10")
            Case 23: ws.Range("H9:H10").Merge
            Case 24: ws.Range("A1:A3").Sort ws.Range("A1"), xlDescending
            Case 25: ws.Name = "Renamed"
            Case 26: ThisWorkbook.Worksheets("Other").Range("A1").Value = 11
            Case 27: ThisWorkbook.Names.Add "Some", "=Data!$A$1"
            Case 28: ws.Range("H9").Insert xlShiftDown
            Case 29: ws.Range("B9").Formula = "=D1"
            Case 30: ws.Range("A1:B2").Name = "Some_more"
        End Select
        Er
        P i & ": " & Arrows(ws, "A1:E5")
    Next
    What_Takes_Arrows_Away = Done()
End Function

Public Function Orders() As String
    Dim ws As Worksheet, i As Long
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = 1
    ws.Range("D4").Formula = "=A1": ws.Range("B6").Formula = "=A1": ws.Range("C2").Formula = "=A1": ws.Range("B2").Formula = "=A1+1"
    ws.Range("F1").Formula = "=SUM(A1:A2)": ws.Range("E1").Formula = "=SUM(A1:A9)": ws.Range("E2").Formula = "=SUM(A1:A2)": ws.Range("D1").Formula = "=SUM(A1:A9)+A1"
    ws.Range("A1").ShowDependents: Er: P Arrows(ws, "A1:A1")
    ws.ClearArrows
    ' Formulas inside a range that is read.
    ws.Range("A1:F6").Clear
    ws.Range("A1").Value = 1: ws.Range("B2").Formula = "=A1": ws.Range("B1").Value = 3: ws.Range("B3").Formula = "=A1*B1": ws.Range("C1").Formula = "=SUM(B1:B3)": ws.Range("C2").Formula = "=SUM(B:B)"
    ws.Range("C1").ShowPrecedents: ws.Range("C1").ShowPrecedents: Er: P Arrows(ws, "A1:C3")
    ws.ClearArrows
    ws.Range("C2").ShowPrecedents: ws.Range("C2").ShowPrecedents: Er: P Arrows(ws, "A1:C3")
    ws.ClearArrows
    ' A circle of formulas.
    ws.Range("E1").Formula = "=F1+1": ws.Range("F1").Formula = "=E1+1": ws.Range("G1").Formula = "=G1+F1"
    For i = 1 To 4
        ws.Range("G1").ShowPrecedents: Er: P Arrows(ws, "E1:G1")
    Next
    For i = 1 To 3
        ws.Range("G1").ShowPrecedents True: Er: P Arrows(ws, "E1:G1")
    Next
    Orders = Done()
End Function

Public Function Trees_Cut() As String
    Dim ws As Worksheet, i As Long, other As Worksheet
    On Error Resume Next
    For i = 1 To 13
        Set ws = Net
        Set other = ThisWorkbook.Worksheets("Other")
        ws.Range("E1").Formula = "=C1"
        Select Case i
            Case 1, 2, 3, 4
                ws.Range("D1").ShowPrecedents: ws.Range("D1").ShowPrecedents: ws.Range("E1").ShowPrecedents
            Case Else
                ws.Range("A1").ShowDependents: ws.Range("A1").ShowDependents
        End Select
        Err.Clear
        Select Case i
            Case 1: ws.Range("D1").Formula = "=C1"
            Case 2: ws.Range("E1").Formula = "=C2"
            Case 3: ws.Range("D1").Value = 1
            Case 4: ws.Range("C2").Formula = "=B1"
            Case 5: ws.Range("C2").Formula = "=B1"
            Case 6: ws.Range("B1").Formula = "=A2"
            Case 7: ws.Range("D1").ClearContents
            Case 8: other.Rows(3).Insert
            Case 9: other.Range("E5").Formula = "=1"
            Case 10: other.Range("F9").Cut other.Range("F10")
            Case 11: Application.Undo
            Case 12: ws.Range("B1:B3").ClearContents
            Case 13: ws.Range("A1").Formula = "=1"
        End Select
        Er
        P i & ": " & Arrows(ws, "A1:E3")
    Next
    Trees_Cut = Done()
End Function

Public Function Circles_And_Shapes() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Net
    ws.Range("D1").ShowPrecedents
    ws.Range("H1:H5").Value = 20: ws.Range("H2").Value = 3
    ws.Range("H1:H6").Validation.Add xlValidateWholeNumber, xlValidAlertStop, xlBetween, 1, 5
    ws.CircleInvalid: Er
    P Arrows(ws, "D1:D1")
    ws.ClearCircles: Er
    ws.Protect
    ws.CircleInvalid: Er
    ws.ClearCircles: Er
    ws.Unprotect
    ws.Cells.Validation.Delete
    ws.CircleInvalid: Er
    ws.ClearCircles: Er
    Circles_And_Shapes = Done()
End Function
