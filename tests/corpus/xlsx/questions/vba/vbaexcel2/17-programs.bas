' Programs as people write them for their sheets: lists, reports, tidying up, looking up.
'== Questions
Option Explicit

Private Sub Orders(ws As Worksheet)
    Dim i As Long, t As Variant, k As Variant
    t = Array("Kiel", "Bonn", "Ulm")
    k = Array("pen", "ink", "pad", "map")
    ws.Range("A1:E1").Value = Array("No", "Town", "Item", "Pieces", "Price")
    For i = 1 To 12
        ws.Cells(i + 1, 1).Value = 1000 + i
        ws.Cells(i + 1, 2).Value = t(i Mod 3)
        ws.Cells(i + 1, 3).Value = k((i * 7) Mod 4)
        ws.Cells(i + 1, 4).Value = (i * 5) Mod 9 + 1
        ws.Cells(i + 1, 5).Value = 0.5 * i + 0.25
    Next
End Sub

' Sums by town with a loop and an array, written back sorted.
Public Function SumsByTown() As String
    Dim ws As Worksheet, last As Long, v As Variant, i As Long, j As Long, n As Long
    Dim names() As String, sums() As Double
    Set ws = Fresh
    Orders ws
    last = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    v = ws.Range("A2:E" & last).Value
    ReDim names(1 To UBound(v, 1)): ReDim sums(1 To UBound(v, 1))
    For i = 1 To UBound(v, 1)
        For j = 1 To n
            If names(j) = v(i, 2) Then Exit For
        Next
        If j > n Then n = n + 1: names(n) = v(i, 2)
        sums(j) = sums(j) + v(i, 4) * v(i, 5)
    Next
    For i = 1 To n
        ws.Cells(i + 1, 7).Value = names(i)
        ws.Cells(i + 1, 8).Value = sums(i)
    Next
    ws.Range("G1:H1").Value = Array("Town", "Sum")
    ws.Range("G1").CurrentRegion.Sort Key1:=ws.Range("H1"), Order1:=xlDescending, Header:=xlYes
    ws.Range("H2:H" & n + 1).NumberFormat = "0.00"
    P Held(ws.Range("G1:H" & n + 1)): Er
    P ws.Range("H2").Text: Er
    SumsByTown = Done()
End Function

' One sheet for each town.
Public Function SheetForEach() As String
    Dim ws As Worksheet, t As Worksheet, c As Range, s As String, r As Long
    Set ws = Fresh
    Orders ws
    For Each c In ws.Range("B2", ws.Cells(ws.Rows.Count, 2).End(xlUp))
        Set t = Nothing
        On Error Resume Next
        Set t = Worksheets(c.Value)
        On Error GoTo 0
        If t Is Nothing Then
            Set t = Worksheets.Add(After:=Worksheets(Worksheets.Count))
            t.Name = c.Value
            ws.Rows(1).Copy t.Rows(1)
        End If
        r = t.Cells(t.Rows.Count, 1).End(xlUp).Row + 1
        c.EntireRow.Copy t.Rows(r)
    Next
    For Each t In Worksheets
        If t.Name <> "Sheet1" And t.Name <> "Data" Then s = s & t.Name & ":" & t.UsedRange.Address(0, 0) & ":" & Application.Sum(t.Columns(4)) & ";"
    Next
    P s: Er
    P ActiveSheet.Name: Er
    SheetForEach = Done()
End Function

' Taking out rows: from below, with a collected range, with a filter.
Public Function TakingOut() As String
    Dim ws As Worksheet, i As Long, u As Range, c As Range
    Set ws = Fresh
    Orders ws
    For i = 13 To 2 Step -1
        If ws.Cells(i, 4).Value < 4 Then ws.Rows(i).Delete
    Next
    P Held(ws.Range("A1:A" & ws.UsedRange.Rows.Count)): Er
    ws.Cells.Clear
    Orders ws
    For Each c In ws.Range("C2:C13")
        If c.Value = "pen" Then
            If u Is Nothing Then Set u = c Else Set u = Union(u, c)
        End If
    Next
    P u.Address: Er: P u.Areas.Count: Er
    u.EntireRow.Delete
    P Held(ws.Range("A1:C" & ws.Cells(ws.Rows.Count, "A").End(xlUp).Row)): Er
    ws.Cells.Clear
    Orders ws
    ws.Range("A1:E13").AutoFilter Field:=2, Criteria1:="Bonn"
    ws.Range("A2:E13").SpecialCells(xlCellTypeVisible).EntireRow.Delete
    ws.AutoFilterMode = False
    P Held(ws.Range("A1:B" & ws.Cells(ws.Rows.Count, "A").End(xlUp).Row)): Er
    ws.Range("B3,B6").ClearContents
    ws.Range("B2:B9").SpecialCells(xlCellTypeBlanks).EntireRow.Delete
    P ws.UsedRange.Address: Er
    TakingOut = Done()
End Function

' A report with a head, borders, totals and the cells to print.
Public Function Report() As String
    Dim ws As Worksheet, last As Long, r As Range, b As Variant
    Set ws = Fresh
    Orders ws
    last = ws.Range("A1").End(xlDown).Row
    With ws
        .Range("F1").Value = "Total"
        .Range("F2:F" & last).Formula = "=D2*E2"
        .Range("A1").EntireRow.Insert
        .Range("A1").Value = "Orders"
        .Range("A1:F1").Merge
        With .Range("A1").Font
            .Bold = True: .Size = 14: .Color = RGB(0, 0, 128)
        End With
        With .Range("A2:F2")
            .Font.Bold = True
            .Interior.Color = RGB(200, 200, 200)
            .Borders(xlEdgeBottom).LineStyle = xlContinuous
            .HorizontalAlignment = xlCenter
        End With
        last = last + 1
        Set r = .Range(.Cells(3, 1), .Cells(last, 6))
        For Each b In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideVertical, xlInsideHorizontal)
            With r.Borders(b)
                .LineStyle = xlContinuous
                .Weight = xlThin
            End With
        Next
        .Cells(last + 1, 1).Value = "Sum"
        .Cells(last + 1, 6).Formula = "=SUM(F3:F" & last & ")"
        .Cells(last + 1, 1).Resize(1, 6).Font.Bold = True
        .Range("E3:F" & last + 1).NumberFormat = "#,##0.00"
        .PageSetup.PrintArea = .Range("A1:F" & last + 1).Address
        P .Cells(last + 1, 6).Value: Er: P .Cells(last + 1, 6).Text: Er: P .Cells(last + 1, 6).Formula: Er
        P r.Borders.LineStyle: Er: P .Range("B5").Borders(xlEdgeLeft).Weight: Er: P .Range("A2").Borders(xlEdgeBottom).LineStyle: Er
        P .PageSetup.PrintArea: Er: P .UsedRange.Address: Er: P .Range("A1").MergeArea.Count: Er
    End With
    Report = Done()
End Function

' Looking up from one list in another.
Public Function LookingUp() As String
    Dim ws As Worksheet, r As Range, c As Range, m As Variant, s As String, first As String
    Set ws = Fresh
    Orders ws
    ws.Range("H1:I5").Value = [{"Item","Shelf";"pen","A1";"ink","B2";"pad","C3";"cap","D4"}]
    For Each c In ws.Range("C2:C13")
        m = Application.VLookup(c.Value, ws.Range("H2:I5"), 2, False)
        If IsError(m) Then c.Offset(0, 3).Value = "?" Else c.Offset(0, 3).Value = m
    Next
    P Held(ws.Range("F2:F13")): Er
    Set r = ws.Range("C:C").Find(What:="map", LookIn:=xlValues, LookAt:=xlWhole)
    If Not r Is Nothing Then
        first = r.Address
        Do
            s = s & r.Row & ","
            r.Interior.ColorIndex = 36
            Set r = ws.Range("C:C").FindNext(r)
        Loop While Not r Is Nothing And r.Address <> first
    End If
    P s: Er
    P Application.WorksheetFunction.CountIf(ws.Range("C2:C13"), "map"): Er
    P Application.WorksheetFunction.Match(1005, ws.Range("A1:A13"), 0): Er
    P ws.Cells(Application.Match("ink", ws.Columns(3), 0), 1).Value: Er
    P Application.Index(ws.Range("A1:E13"), 3, 2): Er
    P Application.WorksheetFunction.Max(ws.Range("D2:D13")) + Application.WorksheetFunction.Min(ws.Range("D2:D13")): Er
    P Application.WorksheetFunction.SumIfs(ws.Range("D2:D13"), ws.Range("B2:B13"), "Kiel", ws.Range("D2:D13"), ">3"): Er
    LookingUp = Done()
End Function

' A cross table from a list.
Public Function CrossTable() As String
    Dim ws As Worksheet, i As Long, r As Variant, c As Variant, t As Range
    Set ws = Fresh
    Orders ws
    Set t = ws.Range("H1")
    t.Value = "Town"
    For i = 2 To 13
        r = Application.Match(ws.Cells(i, 2).Value, ws.Range("H1:H9"), 0)
        If IsError(r) Then r = ws.Range("H10").End(xlUp).Row + 1: ws.Cells(r, "H").Value = ws.Cells(i, 2).Value
        c = Application.Match(ws.Cells(i, 3).Value, ws.Range("H1:P1"), 0)
        If IsError(c) Then c = ws.Range("Z1").End(xlToLeft).Column - 7 + 1: t.Offset(0, c - 1).Value = ws.Cells(i, 3).Value
        t.Cells(r, c).Value = t.Cells(r, c).Value + ws.Cells(i, 4).Value
    Next
    P Held(ws.Range("H1").Resize(5, 6)): Er
    CrossTable = Done()
End Function

' Texts tidied up, split and put together.
Public Function TidyingUp() As String
    Dim ws As Worksheet, c As Range, parts As Variant, i As Long
    Set ws = Fresh
    ws.Range("A1").Value = "  smith ,  anna ": ws.Range("A2").Value = "JONES,bob": ws.Range("A3").Value = "o'neil, Carla Maria": ws.Range("A4").Value = "single"
    For Each c In ws.Range("A1", ws.Range("A1").End(xlDown)).Cells
        parts = Split(c.Value, ",")
        For i = LBound(parts) To UBound(parts)
            c.Offset(0, i + 1).Value = Application.Proper(Trim(parts(i)))
        Next
        c.Offset(0, 3).Value = Trim(c.Offset(0, 2).Value & " " & c.Offset(0, 1).Value)
        c.Offset(0, 4).Value = Len(c.Offset(0, 3).Value)
    Next
    P Held(ws.Range("A1:E4")): Er
    ws.Range("A1:A4").TextToColumns Destination:=ws.Range("G1"), DataType:=xlDelimited, Comma:=True
    P Held(ws.Range("G1:H4")): Er
    ws.Range("J1").Value = Join(Application.Transpose(ws.Range("D1:D4").Value), "; ")
    P ws.Range("J1").Value: Er
    ws.Range("K1:N1").Value = Split("1 2 x 4", " ")
    P Held(ws.Range("K1:N1")): Er
    TidyingUp = Done()
End Function

' Numbers in arrays: read, worked on, written back; a matrix turned; a series filled.
Public Function InArrays() As String
    Dim ws As Worksheet, v As Variant, w() As Double, i As Long, j As Long
    Set ws = Fresh
    ws.Range("A1").Value = 1: ws.Range("A1:A10").DataSeries Rowcol:=xlColumns, Type:=xlLinear, Step:=3
    ws.Range("B1:J1").Formula = "=$A1*COLUMN()": ws.Range("B1:J1").AutoFill ws.Range("B1:J10")
    v = ws.Range("A1:J10").Value
    ReDim w(1 To 10, 1 To 10)
    For i = 1 To 10
        For j = 1 To 10
            w(j, i) = v(i, j) / 2
        Next
    Next
    ws.Range("A12").Resize(UBound(w, 1), UBound(w, 2)).Value = w
    P Held(ws.Range("A12:C14")): Er: P ws.Range("J21").Value: Er: P Application.Sum(ws.Range("A12:J21")): Er
    ws.Range("L1:N2").Value = Application.Transpose(ws.Range("A1:B3").Value)
    P Held(ws.Range("L1:N2")): Er
    ws.Range("L4:N4").Value = Application.WorksheetFunction.Index(v, 2, 0)
    P Held(ws.Range("L4:N4")): Er
    v = ws.Range("A1:C1").Value: P LBound(v, 1) & UBound(v, 1) & LBound(v, 2) & UBound(v, 2): Er
    v = ws.Range("A1").Value: P IsArray(v): Er
    ws.Range("L6:N8").Value = 7: ws.Range("L6:M7").Value = [{1,2;3,4}]: P Held(ws.Range("L6:N8")): Er
    ws.Range("L10:N12").Value = [{1,2;3,4}]: P Held(ws.Range("L10:N12")): Er
    ws.Range("L14:N15").Value = Array(1, 2, 3): P Held(ws.Range("L14:N15")): Er
    ws.Range("L17:L19").Value = Array(1, 2, 3): P Held(ws.Range("L17:L19")): Er
    InArrays = Done()
End Function

' A calendar, with weekends marked.
Public Function Calendar() As String
    Dim ws As Worksheet, d As Date, r As Long, c As Long, n As Long
    Set ws = Fresh
    d = DateSerial(2024, 2, 1)
    ws.Range("A1").Value = d: ws.Range("A1").NumberFormat = "yyyy-mm"
    r = 3
    Do While Month(d) = 2
        c = Weekday(d, vbMonday)
        ws.Cells(r, c).Value = Day(d)
        If c > 5 Then ws.Cells(r, c).Font.Color = vbRed: n = n + 1
        If c = 7 Then r = r + 1
        d = d + 1
    Loop
    P ws.Range("A1").Text: Er: P Held(ws.Range("A3:G7")): Er: P n: Er: P ws.Range("G3").Font.Color: Er: P ws.UsedRange.Address: Er
    Calendar = Done()
End Function

' Errors handled as in larger programs.
Public Function WithHandlers() As String
    Dim ws As Worksheet, i As Long
    On Error GoTo Failed
    Set ws = Fresh
    Application.ScreenUpdating = False
    For i = 1 To 5
        Select Case i
            Case 1: ws.Range("nonsense here").Value = 1
            Case 2: ws.Cells(0, 1).Value = 1
            Case 3: ws.Range("A1").Offset(-1).Select
            Case 4: P Worksheets("nowhere").Name: Er
            Case 5: P Application.WorksheetFunction.VLookup("x", ws.Range("A1:B2"), 2, False): Er
        End Select
NextOne: 
    Next
    Application.ScreenUpdating = True
    WithHandlers = Done()
    Exit Function
Failed: 
    P i & ": " & Err.Number & " " & Err.Source: Er
    Err.Clear
    Resume NextOne
End Function
