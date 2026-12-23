' What members do to the rows a filter hides, and to rows hidden by hand.
'== Questions
Option Explicit

Private Sub Table(ws As Worksheet)
    ws.Cells.Clear
    ws.Range("A1:C1").Value = Array("k", "n", "f")
    ws.Range("A2:A7").Value = Application.Transpose(Array("a", "b", "a", "b", "a", "b"))
    ws.Range("B2:B7").Value = Application.Transpose(Array(1, 2, 3, 4, 5, 6))
    ws.Range("C2:C7").Formula = "=B2*10"
End Sub

Private Sub Ask(ws As Worksheet, byHand As Boolean)
    Dim i As Long, r As Range
    On Error Resume Next
    For i = 1 To 22
        ws.AutoFilterMode = False: ws.Rows.Hidden = False
        Table ws
        If byHand Then
            ws.Range("3:3,5:5,7:7").EntireRow.Hidden = True
        Else
            ws.Range("A1:C7").AutoFilter 1, "a"
        End If
        Err.Clear
        Select Case i
            Case 1: ws.Range("B2:B7").Value = 0
            Case 2: ws.Range("B2:B7").Formula = "=1+1"
            Case 3: ws.Range("B2:B4").Value = Application.Transpose(Array(7, 8, 9))
            Case 4: ws.Range("B2:B7").ClearContents
            Case 5: ws.Range("B2:B7").Interior.Color = vbRed
            Case 6: ws.Range("B2:B7").Copy ws.Range("E2")
            Case 7: ws.Range("A3:C6").EntireRow.Delete
            Case 8: ws.Range("B3:B6").Delete xlShiftUp
            Case 9: ws.Rows(4).Insert
            Case 10: ws.Range("B2:B7").FillDown
            Case 11: ws.Range("B2:B7").Font.Bold = True
            Case 12: ws.Range("H1").Copy ws.Range("B2:B7")
            Case 13: ws.Range("B2:B7").Clear
            Case 14: ws.Range("B2").AutoFill ws.Range("B2:B7"), xlFillSeries
            Case 15: ws.Range("B2:B7").Sort ws.Range("B2"), xlDescending, Header:=xlNo
            Case 16: ws.Range("B2:B7").Replace 5, 55
            Case 17: ws.Range("B2:B7").NumberFormat = "0.0"
            Case 18: ws.Rows("2:7").RowHeight = 20
            Case 19: ws.Range("B2:B7").Value = ws.Range("B2:B7").Value
            Case 20: ws.Range("B3").Value = 77
            Case 21: ws.Range("B2:B7").FormulaR1C1 = "=RC[-1]"
            Case 22: ws.Range("B2:B3,B6:B7").Value = "z"
        End Select
        Note
        ws.AutoFilterMode = False: ws.Rows.Hidden = False
        P i & ": " & Held(ws.Range("A2:C8")): Er
        If i = 6 Then P Held(ws.Range("E2:E8")): Er
        If i = 5 Or i = 13 Then P ws.Range("B2").Interior.Color & " " & ws.Range("B3").Interior.Color & " " & ws.Range("B4").Interior.Color: Er
        If i = 11 Then P ws.Range("B2").Font.Bold & " " & ws.Range("B3").Font.Bold: Er
        If i = 17 Then P ws.Range("B2").NumberFormat & " " & ws.Range("B3").NumberFormat: Er
        If i = 18 Then P ws.Rows(2).RowHeight & " " & ws.Rows(3).RowHeight: Er
    Next
End Sub

Public Function ByFilter() As String
    Ask Fresh, False
    ByFilter = Done()
End Function

Public Function ByHand() As String
    Ask Fresh, True
    ByHand = Done()
End Function

' Whole programs that go over what a filter left.
Public Function Programs() As String
    Dim ws As Worksheet, r As Range, a As Range, n As Long, s As String
    On Error Resume Next
    Set ws = Fresh
    Table ws
    ws.Range("A1:C7").AutoFilter 1, "b"
    Set r = ws.Range("A2:C7").SpecialCells(xlCellTypeVisible)
    P r.Address: Er: P r.Count: Er: P r.Areas.Count: Er: P r.Rows.Count: Er
    For Each a In r.Areas
        s = s & a.Row & " "
    Next
    P s: Er
    For Each a In ws.Range("A2:A7").Cells
        If Not a.EntireRow.Hidden Then n = n + a.Offset(0, 1).Value
    Next
    P n: Er
    ws.AutoFilter.Range.Copy ws.Range("H1"): P Held(ws.Range("H1:J5")): Er
    r.Copy ws.Range("L1"): P Held(ws.Range("L1:N4")): Er
    ws.Range("A2:C7").SpecialCells(xlCellTypeVisible).EntireRow.Delete: ws.AutoFilterMode = False: P Held(ws.Range("A1:C7")): Er
    ws.Range("A1:C4").AutoFilter 1, "zzz"
    Set r = Nothing: Set r = ws.Range("A2:C4").SpecialCells(xlCellTypeVisible): P r Is Nothing: Er
    P ws.Range("A1:A4").SpecialCells(xlCellTypeVisible).Count: Er
    Programs = Done()
End Function
