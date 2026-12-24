' Texts broken over the rows of a range: Range.Justify.

Private Const text = "The quick brown fox jumps over the lazy dog and runs away into the wide forest where nobody ever found it again"

' A new sheet of a workbook whose own font is this one: Excel's new workbooks and the engine's do not have the same.
Private Function Start(Optional ByVal points As Double = 11) As Worksheet
    Dim ws As Worksheet
    Set ws = Fresh
    On Error Resume Next
    ThisWorkbook.Styles.Add "Mine"
    ThisWorkbook.Styles("Normal").Font.Name = "Calibri"
    ThisWorkbook.Styles("Normal").Font.Size = points
    Set Start = ws
End Function

' The rows a text was broken into, by the lengths of their texts.
Private Function Rows_Of(ws As Worksheet, Optional column As Long = 1, Optional count As Long = 40) As String
    Dim i As Long, s As String
    For i = 1 To count
        If Len(ws.Cells(i, column).Value) > 0 Then s = s & " " & Len(ws.Cells(i, column).Value) Else If i < 4 Then s = s & " -"
    Next
    Rows_Of = s
End Function

Public Function Widths() As String
    Dim ws As Worksheet, w As Variant
    On Error Resume Next
    Set ws = Start
    For Each w In Array(3, 5, 6, 7, 8, 8.43, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 22, 24, 26, 28, 30, 33, 36, 40, 45, 50, 60, 70, 80, 90, 100, 120, 150)
        ws.Cells.Clear: ws.Columns(1).ColumnWidth = w: ws.Range("A1").Value = text
        P w & ": " & ws.Range("A1:A40").Justify & Rows_Of(ws): Er
    Next
    Widths = Done()
End Function

Public Function Fonts_Of_Cells() As String
    Dim ws As Worksheet, w As Variant, k As Variant
    On Error Resume Next
    Set ws = Start
    For Each w In Array(10, 20, 35)
        For Each k In Array("size", "bold", "name", "second", "indent", "center", "wrap", "number", "merged", "part")
            ws.Cells.Clear: ws.Columns(1).ColumnWidth = w: ws.Range("A1").Value = text
            Select Case k
                Case "size": ws.Range("A1").Font.Size = 18
                Case "bold": ws.Range("A1").Font.Bold = True
                Case "name": ws.Range("A1").Font.name = "Courier New"
                Case "second": ws.Range("A2:A40").Font.Size = 18
                Case "indent": ws.Range("A1").IndentLevel = 3
                Case "center": ws.Range("A1").HorizontalAlignment = xlCenter
                Case "wrap": ws.Range("A1").WrapText = True
                Case "number": ws.Range("A1").NumberFormat = "@"
                Case "part": ws.Range("A1").Characters(1, 30).Font.Size = 24
            End Select
            Err.Clear
            P k & " " & w & ": " & ws.Range("A1:A40").Justify & Rows_Of(ws) & " " & ws.Range("A1").Font.Size & " " & ws.Range("A2").Font.Size & " " & ws.Range("A2").Font.Bold: Er
        Next
    Next
    Fonts_Of_Cells = Done()
End Function

Public Function Columns_Together() As String
    Dim ws As Worksheet, i As Long
    On Error Resume Next
    Set ws = Start
    For i = 1 To 6
        ws.Cells.Clear: ws.Columns("A:F").ColumnWidth = 5: ws.Columns(2).ColumnWidth = 9.5: ws.Columns(3).Hidden = i > 3
        ws.Range("A1").Value = text
        P i & ": " & ws.Range("A1").Resize(30, i).Justify & Rows_Of(ws): Er
    Next
    ws.Columns(3).Hidden = False
    ws.Cells.Clear: ws.Range("B1").Value = text: P ws.Range("B1:C20").Justify & Rows_Of(ws, 2): Er
    ws.Cells.Clear: ws.Range("B1").Value = text: P ws.Range("A1:C20").Justify & Rows_Of(ws, 2) & Rows_Of(ws, 1): Er
    ws.Cells.Clear: ws.Range("A1").Value = text: ws.Range("B2").Value = 5: P ws.Range("A1:B20").Justify & Rows_Of(ws): Er: P Held(ws.Range("A1:B3")): Er
    ws.Cells.Clear: ws.Range("A1").Value = text: P ws.Range("A1:B20,D1:D3").Justify & Rows_Of(ws): Er
    ws.Cells.Clear: ws.Range("A1").Value = text: P ws.Range("A1").Justify & Rows_Of(ws): Er
    ws.Cells.Clear: ws.Range("A1").Value = text: P ws.Range("A1:B1").Justify & Rows_Of(ws): Er
    ws.Cells.Clear: ws.Range("A1").Value = text: P ws.Columns(1).Justify & Rows_Of(ws): Er
    ws.Cells.Clear: ws.Range("A1").Value = text: P ws.Rows(1).Justify & Rows_Of(ws): Er
    Columns_Together = Done()
End Function

Public Function What_Cells_Hold() As String
    Dim ws As Worksheet, v As Variant
    On Error Resume Next
    Set ws = Start
    ws.Columns(1).ColumnWidth = 9
    For Each v In Array("12 34 56 78 90 12 34", "one =5+5 two =A1 three", "TRUE FALSE TRUE FALSE", "  leading blanks and more", "trailing blanks   ", "one-two-three-four five-six-seven", "a", "1/2/2003 1/2/2003 1/2/2003", "one" & vbLf & "two three four five", "one" & vbTab & "two three four five six", "x" & ChrW(160) & "y one two three four five")
        ws.Range("A1:A20").ClearContents: ws.Range("A1").NumberFormat = "General": ws.Range("A1").Value = v: Err.Clear
        P ws.Range("A1:A20").Justify: Er: P Held(ws.Range("A1:A6")): Er
    Next
    For Each v In Array("=""a text of a formula""", 5, True, "=1/0", "'007 is a text", "#N/A")
        ws.Range("A1:A20").ClearContents: ws.Range("A1").Value = "one two three four": ws.Range("A2").Value = v: Err.Clear
        P ws.Range("A1:A20").Justify: Er: P Held(ws.Range("A1:A6")): Er
    Next
    What_Cells_Hold = Done()
End Function

Public Function Paragraphs() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Start
    ws.Columns(1).ColumnWidth = 12
    ws.Range("A1").Value = "one": ws.Range("A2").Value = "two": ws.Range("A3").Value = "three": ws.Range("A5").Value = "four": ws.Range("A8").Value = "five six seven eight nine ten": ws.Range("A12").Value = "below"
    P ws.Range("A1:A10").Justify: Er: P Held(ws.Range("A1:A13")): Er
    ws.Cells.ClearContents: ws.Range("A2").Value = "one two three four five six": P ws.Range("A1:A10").Justify: Er: P Held(ws.Range("A1:A8")): Er
    ws.Cells.ClearContents: ws.Range("A1").Value = "one two three four five six seven": ws.Range("A3").Value = "in the way": ws.Range("A4").Value = 5: P ws.Range("A1:A2").Justify: Er: P Held(ws.Range("A1:A6")): Er
    ws.Cells.ClearContents: ws.Range("A1").Value = " ": ws.Range("A2").Value = "one two three four": P ws.Range("A1:A5").Justify: Er: P Held(ws.Range("A1:A6")): Er
    ws.Cells.ClearContents: ws.Range("A1").Value = "one two three. ": ws.Range("A2").Value = " four five": P ws.Range("A1:A5").Justify: Er: P Held(ws.Range("A1:A6")): Er
    ws.Cells.ClearContents: ws.Range("A1").Value = "one two three four": ws.Range("A2:A3").Font.Bold = True: ws.Range("A1").Interior.Color = 255: P ws.Range("A1:A5").Justify: Er: P ws.Range("A2").Font.Bold & ws.Range("A2").Interior.Color: Er
    ws.Protect: P ws.Range("A1:A5").Justify: Er: ws.Unprotect
    ws.Cells.Clear: ws.Range("A1").Value = "one two three four five six": ws.Range("A2:B2").Merge: P ws.Range("A1:A5").Justify: Er: P Held(ws.Range("A1:A6")): Er
    ws.Cells.Clear: ws.Range("A1").Value = "one two three four five six": ws.Rows(2).Hidden = True: P ws.Range("A1:A5").Justify: Er: P Held(ws.Range("A1:A6")): Er
    ws.Rows(2).Hidden = False
    ws.Range("D1").Select: ws.Cells.Clear: ws.Range("A1").Value = "one two three four": P ws.Range("A1:A5").Justify: Er: P Selection.Address
    Paragraphs = Done()
End Function

' How much of the columns stays free where the workbook's own font is another size, and with other fonts in the cells.
Public Function Room_By_Font() As String
    Dim ws As Worksheet, w As Variant, k As Variant
    On Error Resume Next
    For Each k In Array(8, 11, 16, 24)
        Set ws = Start(k)
        For Each w In Array(7, 9, 10, 11, 12, 14, 16, 18, 20, 22, 25, 27, 30, 35, 41, 47, 55)
            ws.Cells.Clear: ws.Columns(1).ColumnWidth = w: ws.Range("A1").Value = text
            P k & " " & w & ": " & ws.Range("A1:A40").Justify & Rows_Of(ws): Er
        Next
    Next
    Set ws = Start
    For Each k In Array(8, 14, 20)
        For Each w In Array(10, 14, 18, 22, 27, 35, 47)
            ws.Cells.Clear: ws.Columns(1).ColumnWidth = w: ws.Columns(1).Font.Size = k: ws.Range("A1").Value = text
            P "cells " & k & " " & w & ": " & ws.Range("A1:A40").Justify & Rows_Of(ws): Er
        Next
    Next
    Room_By_Font = Done()
End Function
