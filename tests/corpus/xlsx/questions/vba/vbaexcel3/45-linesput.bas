' The lines around the cells of rows and columns put in, which come from the neighbours on both sides; and which of two cells has the line between them.
Option Explicit

' Gives a cell lines and other looks: a letter for the side (L R T B, D down, U up; F fill, Z size) and a digit for the kind.
Private Sub Lay(c As Range, spec As String)
    Dim i As Long, k, n
    For i = 1 To Len(spec) Step 2
        k = Mid(spec, i, 1): n = Mid(spec, i + 1, 1)
        If k = "F" Then
            c.Interior.Color = Array(0, 255, 65280, 16711680)(CLng(n))
        ElseIf k = "Z" Then
            c.Font.Size = 10 + CLng(n)
        Else
            With c.Borders(Array(7, 10, 8, 9, 5, 6)(InStr("LRTBDU", k) - 1))
                Select Case n
                    Case "1": .LineStyle = 1: .Weight = 2
                    Case "2": .LineStyle = 1: .Weight = -4138
                    Case "3": .LineStyle = -4119
                    Case "4": .LineStyle = 1: .Weight = 2: .Color = 255
                    Case "5": .LineStyle = -4115: .Weight = 2
                End Select
            End With
        End If
    Next
End Sub

Private Function Look(c As Range) As String
    Dim i, n
    For Each i In Array(7, 10, 8, 9, 5, 6)
        n = c.Borders(i).LineStyle
        If n <> -4142 Then Look = Look & " " & i & ":" & n & "/" & c.Borders(i).Weight & "/" & c.Borders(i).Color
    Next
    Look = c.Address(0, 0) & " " & c.Font.Size & " " & c.Interior.Color & Look
End Function

Private Function Specs()
    Specs = Array("L1|", "|L1", "L1|L1", "L1|L4", "L1|L2", "L1R1|L1", "B1|", "|T1", "T1|", "B1|B1", "T1|T1", "B1|T1", "B1|B4", "T1B1|T1B1", "T1B1|B1", "T1B1|T1", "L1R1T1B1|", "L1R1T1B1|L1R1T1B1", "L1R1T1B1|L1R1T1", "|L1R1T1B1", _
        "D1|", "D1|D1", "|D1", "D1U1|D1", "F1L1Z5|F2L1Z6", "F1Z5|F2Z6L1", "F1Z5L1|F2Z6", "L1B1|L1T1", "T2B1|T1B2", "B5|B5", "L3|L3", "L1|L5")
End Function

' Two rows, or two columns, put in between cells of each pair; the cells of two pairs stand apart.
Private Sub Between(rows As Boolean, way As Long, part As Boolean)
    Dim b As Workbook, s, i As Long, p, r As Long
    Set b = Workbooks.Add
    With b.Worksheets(1)
        For Each s In Specs()
            i = i + 1
            p = Split(s, "|")
            If rows Then
                Lay .Cells(2, 3 * i), CStr(p(0)): Lay .Cells(3, 3 * i), CStr(p(1))
            Else
                Lay .Cells(3 * i, 2), CStr(p(0)): Lay .Cells(3 * i, 3), CStr(p(1))
            End If
        Next
        If rows Then
            If part Then .Range("A3:CZ4").Insert -4121, way Else .Rows("3:4").Insert , way
        Else
            If part Then .Range("C1:D130").Insert -4161, way Else .Columns("C:D").Insert , way
        End If
        For i = 1 To UBound(Specs()) + 1
            For r = 2 To 5
                If rows Then T Look(.Cells(r, 3 * i)) Else T Look(.Cells(3 * i, r))
            Next
        Next
    End With
    b.Close False
End Sub

Public Function RowsBefore() As String
    Between True, 0, False
    RowsBefore = Done
End Function

Public Function RowsBehind() As String
    Between True, 1, False
    RowsBehind = Done
End Function

Public Function ColumnsBefore() As String
    Between False, 0, False
    ColumnsBefore = Done
End Function

Public Function ColumnsBehind() As String
    Between False, 1, False
    ColumnsBehind = Done
End Function

Public Function CellsDown() As String
    Between True, 0, True
    CellsDown = Done
End Function

Public Function CellsAside() As String
    Between False, 1, True
    CellsAside = Done
End Function

' The first row and column, which have a neighbour on one side only.
Public Function AtTheEdge() As String
    Dim b As Workbook, way
    For Each way In Array(0, 1)
        Set b = Workbooks.Add
        With b.Worksheets(1)
            Lay .Range("C1"), "L1R1T1B1F1": Lay .Range("A3"), "L1R1T1B1F2"
            .Rows(1).Insert , way
            T Look(.Range("C1")): T Look(.Range("C2"))
            .Columns(1).Insert , way
            T Look(.Range("A4")): T Look(.Range("B4"))
        End With
        b.Close False
    Next
    AtTheEdge = Done
End Function

' Whole rows and columns with formats, beside plain ones and beside others.
Public Function WholeLines() As String
    Dim b As Workbook, c
    Set b = Workbooks.Add
    With b.Worksheets(1)
        .Rows(2).Borders.LineStyle = 1: .Rows(2).Font.Size = 20
        .Rows(3).Insert
        For Each c In Array("A2", "A3", "A4", "J2", "J3", "J4"): T Look(.Range(c)): Next
        .Rows(7).Borders(9).LineStyle = 1: .Rows(8).Borders(9).LineStyle = 1: .Rows(8).Interior.Color = 255
        .Rows(8).Insert
        For Each c In Array("A7", "A8", "A9", "J7", "J8", "J9"): T Look(.Range(c)): Next
        .Columns(4).Borders(10).LineStyle = 1: .Columns(4).Font.Size = 9
        .Columns(5).Insert
        For Each c In Array("D1", "E1", "F1", "D2", "E2", "D20", "E20", "F20"): T Look(.Range(c)): Next
        .Rows(20).Insert
        For Each c In Array("D19", "D20", "D21", "E20"): T Look(.Range(c)): Next
        Lay .Range("D30"), "F1": .Range("D30").Borders.LineStyle = -4142
        .Rows(30).Insert
        For Each c In Array("D29", "D30", "D31"): T Look(.Range(c)): Next
        .Rows(32).Insert
        For Each c In Array("D31", "D32", "D33"): T Look(.Range(c)): Next
    End With
    b.Close False
    WholeLines = Done
End Function

' A framed block of cells: a row under it, one over it, one within, and the same with columns.
Public Function Frames() As String
    Dim b As Workbook, c As Range, i
    Set b = Workbooks.Add
    With b.Worksheets(1)
        For Each i In Array("B2:D5", "B12:D15", "B22:D25")
            .Range(i).Borders.LineStyle = 1: .Range(i).BorderAround 1, -4138
        Next
        .Rows(26).Insert: .Rows(14).Insert: .Rows(2).Insert
        For Each c In .Range("B2:D2,B3:D3,B15:D15,B28:D28").Cells: T Look(c): Next
        .Columns(5).Insert: .Columns(3).Insert: .Columns(2).Insert
        For Each c In .Range("B3:B6,D3:D6,G3:G6").Cells: T Look(c): Next
    End With
    b.Close False
    Frames = Done
End Function

' Within a table, by a row of the sheet and by one of the table's own, and below it.
Public Function InTables() As String
    Dim b As Workbook, c As Range, l As ListObject
    Set b = Workbooks.Add
    With b.Worksheets(1)
        .Range("B2:C6").Value = 1: .Range("B2").Value = "a": .Range("C2").Value = "b"
        Set l = .ListObjects.Add(1, .Range("B2:C6"), , 1)
        l.TableStyle = ""
        Lay .Range("B4"), "L1R1T1B1": Lay .Range("C4"), "B1F1": Lay .Range("C5"), "B1": Lay .Range("B6"), "L1R1T1B1": Lay .Range("C6"), "B3F2"
        .Rows(5).Insert
        For Each c In .Range("B4:C6").Cells: T Look(c): Next
        l.ListRows.Add 3
        For Each c In .Range("B3:C8").Cells: T Look(c): Next
        l.ListRows.Add
        For Each c In .Range("B8:C10").Cells: T Look(c): Next
        l.ListColumns.Add 2
        For Each c In .Range("B4:D9").Cells: T Look(c): Next
    End With
    b.Close False
    InTables = Done
End Function

' One step for the lines of a range: 1 thin by its style, 2 its weight alone, 4 its color alone, 5 dashed, 0 none; A all sides, O around it, X other looks.
Private Sub One(c As Range, spec As String)
    Dim i As Long, k, n
    For i = 1 To Len(spec) Step 2
        k = Mid(spec, i, 1): n = Mid(spec, i + 1, 1)
        If k = "A" And n = "4" Then
            c.Borders.Color = 255
        ElseIf k = "A" And n = "2" Then
            c.Borders.Weight = -4138
        ElseIf k = "A" Then
            c.Borders.LineStyle = IIf(n = "0", -4142, 1)
        ElseIf k = "O" And n = "4" Then
            c.BorderAround 1, 2, Color:=255
        ElseIf k = "O" Then
            c.BorderAround 1, 2
        ElseIf k = "X" Then
            c.Font.Bold = True: c.Interior.Color = 255
        Else
            With c.Borders(Array(7, 10, 8, 9, 5, 6, 11, 12)(InStr("LRTBDUVH", k) - 1))
                Select Case n
                    Case "0": .LineStyle = -4142
                    Case "1": .LineStyle = 1
                    Case "2": .Weight = -4138
                    Case "4": .Color = 255
                    Case "5": .LineStyle = -4115
                End Select
            End With
        End If
    Next
End Sub

' The lines a cell has itself, seen at a copy of it that stands alone.
Private Function Owned(c As Range) As String
    c.Copy c.Worksheet.Range("A200")
    Owned = Mid(Look(c.Worksheet.Range("A200")), 9)
    c.Worksheet.Range("A200").Clear
End Function

' Which of two cells has the line between them once both were given lines: the first one's, then those of the cell on one of its sides.
Private Sub Owners(down As Long, right As Long, ParamArray specs())
    Dim b As Workbook, s, p
    Set b = Workbooks.Add
    With b.Worksheets(1)
        For Each s In specs
            .Cells.Clear
            p = Split(s, "|")
            One .Range("E5"), CStr(p(0))
            One .Range("E5").Offset(down, right), CStr(p(1))
            T s & ":" & Owned(.Range("E5")) & " |" & Owned(.Range("E5").Offset(down, right))
        Next
    End With
    b.Close False
End Sub

Public Function Below() As String
    Owners 1, 0, "B1|T1", "B1|T2", "B1|T4", "B1|T5", "B1|T0", "B1|B1", "B1|B2", "B1|B4", "B1|B0", "B1|L1", "B1|L4", "B1|D1", "B1|X1", "B1|A1", "B1|A0", "B1|O1", "B2|B1", "B5|L1", "T1B1|B1", "B2|L2", "B1B4|L1", "B1B4|L4", "B1|L1R1", "B1|T1T4", "B1|T1T0", "B1|B1B0", "B1B4|T1", "B1B4|A1", "B1|D4", "B1B4|T1T4", "B1B4|O1", "B1|O4", "B2|O1", "B2|A1", "B1|A2", "B1|A4", "B5|A1", "B5|O1"
    Below = Done
End Function

Public Function Above() As String
    Owners -1, 0, "T1|B1", "T1|B2", "T1|B4", "T1|B5", "T1|B0", "T1|T1", "T1|T4", "T1|L1", "T1|L4", "T1|A1", "T1|A0", "T1|O1", "T1|X1", "T1|D1", "T1|T1T0", "T2|A1", "T2|O1", "T1|O4", "T1|A4"
    Above = Done
End Function

Public Function Right_() As String
    Owners 0, 1, "R1|L1", "R1|L2", "R1|L4", "R1|L0", "R1|R1", "R1|R4", "R1|T1", "R1|T4", "R1|A1", "R1|A0", "R1|O1", "R1|X1"
    Right_ = Done
End Function

Public Function Left_() As String
    Owners 0, -1, "L1|R1", "L1|R2", "L1|R4", "L1|R0", "L1|L1", "L1|L4", "L1|B1", "L1|B4", "L1|A1", "L1|A0", "L1|O1", "L1|X1"
    Left_ = Done
End Function

' The same with ranges of cells of which only some have a line at the edge, and with whole rows and columns.
Public Function Ranges_() As String
    Dim b As Workbook, s, c
    Set b = Workbooks.Add
    With b.Worksheets(1)
        For Each s In Array("B1", "L1", "B4", "T1", "T0", "A1", "A0", "O1", "V1", "H1", "D1")
            .Cells.Clear
            One .Range("D4"), "B1": One .Range("B6"), "R1": One .Range("F5"), "L1": One .Range("E7"), "T1"
            One .Range("C5:E6"), CStr(s)
            T CStr(s)
            For Each c In Array("D4", "B6", "F5", "E7", "C5", "D5", "E5", "C6", "D6", "E6"): T CStr(c) & Owned(.Range(c)): Next
        Next
        For Each s In Array("B1", "T1", "B4", "A1", "A0")
            .Cells.Clear
            One .Rows(4), "B1": One .Range("D6"), "T1"
            One .Rows(5), CStr(s)
            T CStr(s)
            For Each c In Array("A4", "D4", "A5", "D5", "A6", "D6"): T CStr(c) & Owned(.Range(c)): Next
        Next
        For Each s In Array("R1", "L1", "R4", "A1", "A0")
            .Cells.Clear
            One .Columns(4), "R1": One .Range("F4"), "L1"
            One .Columns(5), CStr(s)
            T CStr(s)
            For Each c In Array("D1", "D4", "E1", "E4", "F1", "F4"): T CStr(c) & Owned(.Range(c)): Next
        Next
    End With
    b.Close False
    Ranges_ = Done
End Function
