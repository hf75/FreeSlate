' What clearing, deleting and overwriting does to tables, what filters without criteria mean, and what TextToColumns keeps of its arguments.
'== Questions
Option Explicit

Private Function Table(ws As Worksheet, Optional address As String = "B2", Optional headers As Boolean = True) As ListObject
    Dim i As Long
    For i = ws.ListObjects.Count To 1 Step -1: ws.ListObjects(i).Unlist: Next
    ws.Cells.Clear
    With ws.Range(address)
        .Resize(1, 3).Value = Array("Item", "Count", "Price")
        .Offset(1).Resize(1, 3).Value = Array("pen", 3, 1.5)
        .Offset(2).Resize(1, 3).Value = Array("ink", 1, 4)
        .Offset(3).Resize(1, 3).Value = Array("pad", 2, 2.25)
        Set Table = ws.ListObjects.Add(xlSrcRange, .Resize(4, 3), , IIf(headers, xlYes, xlNo))
    End With
End Function

Private Sub Tell(what As String, ws As Worksheet)
    Dim t As String, i As Long
    Note
    t = what & ": "
    For i = 1 To ws.ListObjects.Count
        t = t & At(ws.ListObjects(i).Range) & " rows " & ws.ListObjects(i).ListRows.Count & " "
    Next
    P t & Held(ws.Range("A1:E8")): Er
End Sub

Public Function Cleared() As String
    Dim ws As Worksheet, t As ListObject
    On Error Resume Next
    Set ws = Fresh
    Set t = Table(ws): ws.Range("B2:D5").Clear: Tell "Clear the table", ws: P t.Name <> "": Er
    Set t = Table(ws): ws.Range("A1:E9").Clear: Tell "Clear more", ws
    Set t = Table(ws): ws.Range("B3:D5").Clear: Tell "Clear the data", ws
    Set t = Table(ws): ws.Range("B2:D2").Clear: Tell "Clear the header", ws
    Set t = Table(ws): ws.Range("B2:C5").Clear: Tell "Clear two columns", ws
    Set t = Table(ws): ws.Range("B2:D5").ClearContents: Tell "ClearContents of the table", ws
    Set t = Table(ws): ws.Cells.ClearContents: Tell "ClearContents of all", ws
    Set t = Table(ws): ws.Range("B2:D5").ClearFormats: Tell "ClearFormats", ws
    Set t = Table(ws): ws.Range("B3:D5").ClearContents: Tell "ClearContents of the data", ws
    Set t = Table(ws): t.ShowTotals = True: ws.Range("B2:D6").Clear: Tell "Clear with totals", ws
    Set t = Table(ws): t.ShowTotals = True: ws.Range("B2:D5").Clear: Tell "Clear all but the totals", ws
    Set t = Table(ws): ws.Range("G1").Value = 7: ws.Range("G1").Copy ws.Range("B2:D5"): Tell "Copy over", ws
    Set t = Table(ws): ws.Range("G1:I4").Value = 7: ws.Range("G1:I4").Cut ws.Range("B2"): Tell "Cut over", ws
    Set t = Table(ws): ws.Range("B2:D5").Value = 8: Tell "Value over", ws
    Set t = Table(ws): ws.Range("B2:D5").Delete: Tell "Delete the table", ws
    Set t = Table(ws): ws.Range("A1:E6").Delete xlShiftToLeft: Tell "Delete more to the left", ws
    Set t = Table(ws): ws.Rows("2:5").Delete: Tell "Delete its rows", ws
    Set t = Table(ws): ws.Columns("B:D").Delete: Tell "Delete its columns", ws
    Set t = Table(ws): ws.Cells.Delete: Tell "Delete all", ws
    Set t = Table(ws): t.Delete: Tell "ListObject.Delete", ws
    Cleared = Done()
End Function

Public Function Emptied() As String
    Dim ws As Worksheet, t As ListObject, r As Range
    On Error Resume Next
    Set ws = Fresh
    Set t = Table(ws, , False): Tell "no headers", ws: t.ShowHeaders = False: Tell "headers hidden", ws: t.DataBodyRange.Delete: Tell "no headers, all rows deleted", ws
    Set t = Table(ws): ws.Range("F4").Value = 5: ws.Range("B4").Interior.Color = vbYellow: ws.Range("B3").Font.Bold = True: Set r = t.DataBodyRange: r.Delete: Tell "all rows", ws: P r.Address: Er: P ws.Range("B3").Font.Bold: Er: P ws.Range("B3").Interior.ColorIndex: Er
    Set t = Table(ws): ws.Range("F3").Value = 5: ws.Range("E3").Value = 6: ws.Rows("3:5").Delete: Tell "whole rows, cells beside", ws
    Set t = Table(ws): ws.Range("E3").Formula = "=[@Count]*2": Tell "a formula", ws: t.DataBodyRange.Delete: Tell "deleted", ws: ws.Range("C3").Value = 4: Tell "typed", ws: P ws.Range("E3").Formula: Er
    Set t = Table(ws): ws.Range("H1").Formula = "=SUM(D3:D5)": ws.Range("H2").Formula = "=B3": ws.Range("H3").Formula = "=B4": ws.Range("H4").Formula = "=SUM(" & t.Name & "[Count])": t.DataBodyRange.Delete: Note: P Held(ws.Range("H1:H4")): Er
    Set t = Table(ws): ws.Range("B4:D5").Delete: Tell "two rows", ws: ws.Range("B3:D3").Delete: Tell "the last one", ws: ws.Range("B3:D3").Delete: Tell "the empty one", ws: ws.Rows(3).Delete: Tell "its row", ws
    Set t = Table(ws): t.ListRows(1).Delete: t.ListRows(1).Delete: t.ListRows(1).Delete: Tell "ListRow by ListRow", ws: t.ListRows(1).Delete: Note
    Emptied = Done()
End Function

Public Function Linked() As String
    Dim ws As Worksheet, t As ListObject
    On Error Resume Next
    Set ws = Fresh
    Set t = Table(ws)
    t.Refresh: P "Refresh " & Err.Number: Er: Err.Clear
    t.Unlink: P "Unlink " & Err.Number: Er: Err.Clear
    P t.SharePointURL: Er
    P t.XmlMap Is Nothing: Er
    P t.Comment: Er: P t.AlternativeText: Er: P t.Summary: Er
    Linked = Done()
End Function

Public Function Written_Over() As String
    Dim ws As Worksheet, t As ListObject, v As Variant
    On Error Resume Next
    Set ws = Fresh
    Set t = Table(ws): v = ws.Range("B2:D5").Value: ws.Range("B2:D5").Value = v: Tell "its own values", ws
    Set t = Table(ws): v = ws.Range("A1:E6").Value: ws.Range("A1:E6").Value = v: Tell "more values", ws
    Set t = Table(ws): ws.Range("B2:D5").Formula = "=1": Tell "a formula", ws
    Set t = Table(ws): ws.Range("B2:D5").Value = "x": Tell "a text", ws
    Set t = Table(ws): ws.Range("B2:D5").Value2 = 8: Tell "Value2", ws
    Set t = Table(ws): ws.Range("B2:D5").FormulaR1C1 = "8": Tell "FormulaR1C1", ws
    Set t = Table(ws): ws.Range("A1:E6").Value = 8: Tell "a larger range", ws
    Set t = Table(ws): ws.Range("B2:D4").Value = 8: Tell "all but a row", ws
    Set t = Table(ws): ws.Range("B2:C5").Value = 8: Tell "all but a column", ws
    Set t = Table(ws): ws.Range("B2:D5").Value = Array(1, 2, 3): Tell "a line of values", ws
    Set t = Table(ws): ws.Range("B2:D5").FormulaArray = "=1": Tell "an array formula", ws
    Set t = Table(ws): ws.Range("B2:D2").Copy ws.Range("B2:D5"): Tell "its header copied over", ws
    Set t = Table(ws): ws.Range("B2:D5").FillDown: Tell "FillDown", ws
    Set t = Table(ws): ws.Range("B2:D5").Replace "pen", "ink": Tell "Replace", ws
    Set t = Table(ws): ws.Range("B2:D5").Value = Empty: Tell "Empty", ws
    Set t = Table(ws): ws.Range("B2:D5").Value = "": Tell "an empty text", ws
    Written_Over = Done()
End Function

Public Function Bare_Filters() As String
    Dim ws As Worksheet, t As ListObject, i As Long
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1").Value = "N": For i = 1 To 14: ws.Cells(i + 1, 1).Value = i: Next
    ws.Range("A3").Interior.Color = vbRed: ws.Range("A4").Font.Color = vbBlue
    Bare ws, xlTop10Items: Bare ws, xlBottom10Items: Bare ws, xlTop10Percent: Bare ws, xlBottom10Percent
    Bare ws, xlFilterCellColor: Bare ws, xlFilterFontColor: Bare ws, xlFilterIcon: Bare ws, xlFilterDynamic: Bare ws, xlFilterValues: Bare ws, xlAnd: Bare ws, xlOr
    Bare ws, 12: Bare ws, 13: Bare ws, 14: Bare ws, 0: Bare ws, 99
    Bare_Filters = Done()
End Function

Private Sub Bare(ws As Worksheet, way As Long)
    Dim f As Filter, i As Long, t As String
    On Error Resume Next
    ws.AutoFilterMode = False
    ws.Range("A1").AutoFilter 1, Operator:=way
    t = way & ": " & Err.Number: Err.Clear
    For i = 1 To 15: t = t & IIf(ws.Rows(i).Hidden, "-", "x"): Next
    Set f = ws.AutoFilter.Filters(1)
    P t & " " & f.On: Er
    P f.Operator: Er: P f.Criteria1: Er: P f.Count: Er
End Sub

Private Sub Split(ws As Worksheet, text As Variant, Optional way As Long)
    ws.Range("C1:M1").Clear
    ws.Range("A1").Value = text
    Err.Clear
    If way = 1 Then ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited
    If way = 2 Then ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, Comma:=True, TrailingMinusNumbers:=True
    If way = 3 Then ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, xlTextQualifierSingleQuote, Comma:=True
    If way = 4 Then ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, xlTextQualifierDoubleQuote
    If way = 5 Then ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, FieldInfo:=Array(2, 2)
    If way = 6 Then ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, FieldInfo:=Array(Array(2, 2))
    If way = 7 Then ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, DecimalSeparator:=".", ThousandsSeparator:=" "
    If way = 8 Then ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, DecimalSeparator:="."
    If way = 9 Then ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, ThousandsSeparator:="'"
    Note
    P Held(ws.Range("C1:H1")): Er
End Sub

Public Function Kept_Arguments() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    Split ws, "5-,6", 2: Split ws, "5-,6", 1
    Split ws, "a,'b,c',""d,e""", 3: Split ws, "a,'b,c',""d,e""", 1: Split ws, "a,'b,c',""d,e""", 4: Split ws, "a,'b,c',""d,e""", 1
    Split ws, "1,2,3", 5: Split ws, "1,2,3", 6: Split ws, "1,2,3", 1
    Split ws, "1.5,1 000,1 000.25,2.5", 7: Split ws, "1.5,1 000,1 000.25,2.5", 1: Split ws, "1.5,1 000,2.5", 8: Split ws, "1'000,1.000,2.5", 9
    ws.Range("A1").FormulaLocal = "=1+2,5": ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, Comma:=True: Note: P Held(ws.Range("A1:F1")): Er
    ws.Range("A1").Formula = "=SUM(1,2)": ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, Comma:=True: Note: P Held(ws.Range("A1:F1")): Er
    ws.Range("A1").Formula = "=A2&""x""": ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, Comma:=True: Note: P Held(ws.Range("A1:F1")): Er
    ws.Range("A1").Value = "=B1;=SUM(1;2);=SUM(1,5;2);@SUM(1);-A1;+A1;-(5)": ws.Range("A1").Value = "'" & "=B1;=SUM(1;2);=SUM(1,5;2);@SUM(1);-A1;+A1;-(5)": ws.Range("A1").TextToColumns ws.Range("C1"), xlDelimited, Comma:=False, Semicolon:=True: Note: P Held(ws.Range("C1:M1")): Er
    Kept_Arguments = Done()
End Function
