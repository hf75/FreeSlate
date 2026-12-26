' Each in a workbook of its own
' The looks AutoFormat gives to tables: runs of cells that look the same, row by row.
Private Function Side(b As Border) As String
    If b.LineStyle = xlNone Then Side = "-": Exit Function
    Side = IIf(b.LineStyle = xlDouble, "d", IIf(b.LineStyle = xlContinuous, "", b.LineStyle)) & Mid$("hairthinthckmedi", IIf(b.Weight = xlMedium, 13, b.Weight * 4 - 3), 1) & IIf(b.ColorIndex = xlAutomatic, "", b.ColorIndex)
End Function

Private Function Look(c As Range) As String
    Look = IIf(c.Font.Size = 11, "", c.Font.Size) & IIf(c.Font.Bold, "b", "") & IIf(c.Font.Italic, "i", "") & IIf(c.Font.Underline = xlUnderlineStyleNone, "", "u" & c.Font.Underline) & IIf(c.Font.ColorIndex = xlAutomatic Or c.Font.ColorIndex = 1, "", "c" & c.Font.ColorIndex)
    If c.NumberFormat <> "General" Then Look = Look & " " & Left$(c.NumberFormat, 6)
    If c.HorizontalAlignment <> xlGeneral Then Look = Look & " " & Switch(c.HorizontalAlignment = xlLeft, "l", c.HorizontalAlignment = xlRight, "r", c.HorizontalAlignment = xlCenter, "m", True, c.HorizontalAlignment)
    Look = Look & " " & Side(c.Borders(xlEdgeLeft)) & Side(c.Borders(xlEdgeRight)) & Side(c.Borders(xlEdgeTop)) & Side(c.Borders(xlEdgeBottom))
    If c.Interior.Pattern <> xlNone Then Look = Look & " " & c.Interior.ColorIndex & "/" & c.Interior.PatternColorIndex & IIf(c.Interior.Pattern = xlSolid, "", "/" & c.Interior.Pattern)
End Function

Private Function Looks(area As Range) As String
    Dim r As Long, c As Long, t As String, n As Long, last As String
    For r = 1 To area.Rows.Count
        t = "": last = Look(area.Cells(r, 1)): n = 1
        For c = 2 To area.Columns.Count
            If Look(area.Cells(r, c)) = last Then
                n = n + 1
            Else
                t = t & n & "x" & last & "; ": last = Look(area.Cells(r, c)): n = 1
            End If
        Next
        Looks = Looks & " | " & t & n & "x" & last
    Next
End Function

Private Sub Filled(s As Worksheet, n As String)
    Dim r As Long, c As Long
    s.Cells.Clear
    Select Case n
    Case "plain"
        For r = 2 To 6: For c = 2 To 4: s.Cells(r, c).Value = IIf(r = 2, "Col" & c, r * c): Next: Next
    Case "three texts"
        For r = 2 To 6: For c = 2 To 4: s.Cells(r, c).Value = IIf(r < 5, "Col" & c, r * c): Next: Next
    Case "all texts"
        For r = 2 To 6: For c = 2 To 4: s.Cells(r, c).Value = "t" & r * c: Next: Next
    Case "both"
        s.Range("B2:J2").Value = Array("", "Jan", "Feb", "Mar", "Q1", "Apr", "May", "Q2", "All")
        For r = 3 To 10
            s.Cells(r, 2).Value = "Row" & r
            For c = 3 To 9: s.Cells(r, c).Value = r * c: Next
            s.Cells(r, 6).Formula = "=SUM(C" & r & ":E" & r & ")"
            s.Cells(r, 9).Formula = "=SUM(G" & r & ":H" & r & ")"
            s.Cells(r, 10).Formula = "=F" & r & "+I" & r
        Next
        For c = 3 To 10
            s.Cells(6, c).FormulaR1C1 = "=SUM(R[-3]C:R[-1]C)"
            s.Cells(9, c).FormulaR1C1 = "=SUM(R[-2]C:R[-1]C)"
            s.Cells(10, c).FormulaR1C1 = "=R[-1]C+R[-4]C"
        Next
    Case "deep"
        s.Range("B2:D2").Value = Array("", "a", "b")
        For r = 3 To 12: s.Cells(r, 2).Value = "Row" & r: For c = 3 To 4: s.Cells(r, c).Value = r * c: Next: Next
        For c = 3 To 4
            s.Cells(5, c).FormulaR1C1 = "=SUM(R[-2]C:R[-1]C)"
            s.Cells(7, c).FormulaR1C1 = "=SUM(R[-1]C)"
            s.Cells(8, c).FormulaR1C1 = "=R[-1]C+R[-3]C"
            s.Cells(10, c).FormulaR1C1 = "=SUM(R[-1]C)"
            s.Cells(11, c).FormulaR1C1 = "=SUM(R[-1]C)"
            s.Cells(12, c).FormulaR1C1 = "=R[-1]C+R[-4]C"
        Next
    Case "above"
        s.Range("B2:G2").Value = Array("", "All", "Jan", "Feb", "Mar", "Apr")
        For r = 3 To 7
            s.Cells(r, 2).Value = "Row" & r
            For c = 4 To 7: s.Cells(r, c).Value = r * c: Next
            s.Cells(r, 3).Formula = "=SUM(D" & r & ":G" & r & ")"
        Next
        For c = 3 To 7: s.Cells(3, c).FormulaR1C1 = "=SUM(R[1]C:R[4]C)": Next
    Case "two headers"
        s.Range("B2:E2").Value = Array("", "Year", "", "All")
        s.Range("B3:E3").Value = Array("", "Jan", "Feb", "")
        For r = 4 To 6
            s.Cells(r, 2).Value = "Row" & r
            For c = 3 To 4: s.Cells(r, c).Value = r * c: Next
            s.Cells(r, 5).Formula = "=SUM(C" & r & ":D" & r & ")"
        Next
        For c = 3 To 5: s.Cells(6, c).FormulaR1C1 = "=SUM(R[-2]C:R[-1]C)": Next
    Case "two labels"
        s.Range("B2:F2").Value = Array("", "", "Jan", "Feb", "All")
        For r = 3 To 6
            s.Cells(r, 2).Value = "Row" & r
            s.Cells(r, 3).Value = "k" & r
            For c = 4 To 5: s.Cells(r, c).Value = r * c: Next
            s.Cells(r, 6).Formula = "=SUM(D" & r & ":E" & r & ")"
        Next
        For c = 4 To 6: s.Cells(6, c).FormulaR1C1 = "=SUM(R[-3]C:R[-1]C)": Next
    Case "behind"
        s.Range("B2:C2").Value = Array("", "Jan")
        For r = 3 To 8: s.Cells(r, 2).Value = "Row" & r: s.Cells(r, 3).Value = r: Next
        s.Range("C5").Formula = "=SUM(C3:C4)"
    End Select
End Sub

Private Function All(n As String, area As String) As String
    Dim s As Worksheet, k As Variant
    Set s = ActiveWorkbook.Worksheets(1)
    For Each k In Array(-4154, 1, 2, 3, 4, 5, 6, 17, 7, 8, 9, 10, 11, 12, 13, 14)
        Filled s, n
        s.Range(area).AutoFormat k
        P k & Looks(s.Range(area))
    Next
    All = Done
End Function

Function NoTotals() As String
    NoTotals = All("plain", "B2:D6")
End Function
Function ThreeRowsOfTexts() As String
    ThreeRowsOfTexts = All("three texts", "B2:D6")
End Function
Function Texts() As String
    Texts = All("all texts", "B2:D6")
End Function
Function BothWays() As String
    BothWays = All("both", "B2:J10")
End Function
Function Deep() As String
    Deep = All("deep", "B2:D12")
End Function
Function Above() As String
    Above = All("above", "B2:G7")
End Function
Function TwoHeaders() As String
    TwoHeaders = All("two headers", "B2:E6")
End Function
Function TwoLabels() As String
    TwoLabels = All("two labels", "B2:F6")
End Function
Function Behind() As String
    Behind = All("behind", "B2:C8")
End Function
Function Nothing4() As String
    Nothing4 = All("", "B2:E6")
End Function
Function NothingSmall() As String
    NothingSmall = All("", "B2:C3")
End Function
Function NothingNarrow() As String
    NothingNarrow = All("", "B2:B4")
End Function

' Other numbers, places it does not go to, and what it leaves alone.
Function Odds() As String
    Dim s As Worksheet, k As Variant, r As Range
    Set s = ActiveWorkbook.Worksheets(1)
    Set r = s.Range("B2:D6")
    On Error Resume Next
    For Each k In Array(-4142, 0, 15, 16, 18, 19, 20, 21, 30, 32, 42, 43, 99, -1)
        Filled s, "plain"
        r.Font.Italic = True
        Err.Clear
        r.AutoFormat k
        P k & " " & Err.Number & Looks(r)
    Next
    Filled s, "plain"
    r.AutoFormat
    P Looks(r)
    Filled s, "plain"
    Err.Clear
    s.Range("C3").AutoFormat 4
    P Err.Number & Looks(r)
    Filled s, "plain"
    Err.Clear
    s.Range("F9").AutoFormat 4
    P Err.Number
    Err.Clear
    s.Range("B2:C3,D5:D6").AutoFormat 4
    P Err.Number
    For Each k In Array(3, -4142)
        Filled s, "plain"
        r.Font.Size = 20: r.NumberFormat = "0.0": r.WrapText = True: r.HorizontalAlignment = xlCenter: r.VerticalAlignment = xlTop: r.Orientation = 45: r.Interior.Color = vbYellow: r.Locked = False
        r.Borders.LineStyle = xlDash: r.Borders(xlDiagonalUp).LineStyle = xlContinuous: r.IndentLevel = 0: r.Font.Strikethrough = True
        r.AutoFormat k
        P k & Looks(r)
        P s.Range("C4").VerticalAlignment & " " & s.Range("C4").WrapText & " " & s.Range("C4").Orientation & " " & s.Range("C4").Locked & " " & s.Range("C4").Borders(xlDiagonalUp).LineStyle & " " & s.Range("C4").Font.Strikethrough
        P Side(s.Range("A3").Borders(xlEdgeRight)) & Side(s.Range("C1").Borders(xlEdgeBottom))
    Next
    ' Part by part.
    For Each k In Array(1, 2, 3, 4, 5)
        Filled s, "both"
        s.Range("B2:J10").Interior.Color = vbYellow: s.Range("B2:J10").Font.Color = vbRed: s.Range("B2:J10").Borders.LineStyle = xlDash: s.Range("B2:J10").HorizontalAlignment = xlCenter
        s.Range("B2:J10").AutoFormat 4, k <> 1, k <> 2, k <> 3, k <> 4, k <> 5
        P Looks(s.Range("B2:J10"))
    Next
    ' The size of the workbook's font.
    For Each k In Array(7, 8, 9, 10.5, 12, 13, 14, 36)
        ActiveWorkbook.Styles("Normal").Font.Size = k
        Filled s, "both"
        s.Range("B2:J10").AutoFormat 4
        P s.Range("B2").Font.Size & " " & s.Range("C2").Font.Size & " " & s.Range("C3").Font.Size & " " & s.Range("B6").Font.Size
    Next
    Odds = Done
End Function

' Columns and rows are made to fit, unless told not to.
Function Fitted() As String
    Dim s As Worksheet, k As Variant, c As Long, t As String
    Set s = ActiveWorkbook.Worksheets(1)
    For Each k In Array(True, False)
        Filled s, "both"
        s.Columns("A:K").ColumnWidth = 15
        s.Rows("1:12").RowHeight = 30
        s.Range("B2:J10").AutoFormat 1, Width:=k
        t = ""
        For c = 1 To 11: t = t & " " & (s.Columns(c).ColumnWidth < 15): Next
        P t
        P (s.Rows(1).RowHeight < 30) & " " & (s.Rows(2).RowHeight < 30) & " " & (s.Rows(10).RowHeight < 30) & " " & (s.Rows(11).RowHeight < 30)
    Next
    Fitted = Done
End Function

' Heights that are no whole pixels.
Function Heights() As String
    Dim s As Worksheet, k As Variant
    Set s = ActiveWorkbook.Worksheets(1)
    For Each k In Array(0.01, 0.07, 0.08, 0.27, 0.28, 0.67, 0.68, 0.83, 12, 12.34, 15.2, 17, 20, 33.33, 40, 40.1, 40.3, 40.51, 40.75, 50.1, 100.99, 409, 409.5)
        s.Rows(3).RowHeight = k
        P s.Rows(3).RowHeight & " " & s.Rows(3).Height & " " & s.Rows(3).Hidden
    Next
    Heights = Done
End Function
