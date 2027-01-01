' What the formats given in a copy of a shared workbook become when the copy is merged into the workbook it is one of.
Option Explicit

Private Function Own(f As String) As String
    Own = ThisWorkbook.Path & "\" & f
End Function

Private Function Look(c As Range) As String
    Dim t As String, i
    With c
        t = c.Address(0, 0) & ":"
        If .Font.Bold Then t = t & " b"
        If .Font.Italic Then t = t & " i"
        If .Font.Strikethrough Then t = t & " s"
        If .Font.Underline <> -4142 Then t = t & " u" & .Font.Underline
        If .Font.Superscript Then t = t & " super"
        If .Font.Size <> 11 Then t = t & " " & .Font.Size
        If .Font.Name <> "Calibri" And .Font.Name <> "Aptos Narrow" Then t = t & " " & .Font.Name
        If .Font.Color <> 0 Then t = t & " ink" & .Font.Color
        If .Interior.Pattern <> -4142 Then t = t & " fill" & .Interior.Pattern & "/" & .Interior.Color
        If .NumberFormat <> "General" Then t = t & " [" & .NumberFormat & "]"
        If .HorizontalAlignment <> 1 Then t = t & " h" & .HorizontalAlignment
        If .VerticalAlignment <> -4107 Then t = t & " v" & .VerticalAlignment
        If .WrapText Then t = t & " wrap"
        If .ShrinkToFit Then t = t & " shrink"
        If .IndentLevel <> 0 Then t = t & " in" & .IndentLevel
        If .Orientation <> -4128 Then t = t & " turn" & .Orientation
        If Not .Locked Then t = t & " open"
        If .FormulaHidden Then t = t & " hidden"
        For i = 5 To 10
            If .Borders(i).LineStyle <> -4142 Then t = t & " line" & i & "=" & .Borders(i).LineStyle & "," & .Borders(i).Weight & "," & .Borders(i).Color
        Next
    End With
    Look = t
End Function

Private Sub Looks(s As Worksheet, where As String)
    Dim c As Range
    For Each c In s.Range(where).Cells: T Look(c): Next
End Sub

' A shared workbook and the copy of it that is changed.
Private Function Parted(name As String) As Workbook
    Dim b As Workbook, i
    Set b = Workbooks.Add
    With b.Worksheets(1)
        For i = 1 To 12: .Cells(i, 1).Value = i: .Cells(i, 2).Value = "t" & i: .Cells(i, 3).Value = i / 4: Next
        .Range("E1:F2").Font.Bold = True: .Range("E1:F2").Interior.Color = vbRed
        .Range("E3").NumberFormat = "0.00": .Range("E4:F4").HorizontalAlignment = -4108: .Range("E4:F4").WrapText = True: .Range("E4:F4").VerticalAlignment = -4160
        .Range("E6:F8").Borders.LineStyle = 1
    End With
    b.SaveAs Own(name & ".xlsx"), 51, AccessMode:=2
    b.SaveCopyAs Own(name & "-copy.xlsx")
    Set Parted = b
End Function

Private Function Copy_(name As String) As Workbook
    Set Copy_ = Workbooks.Open(Own(name & "-copy.xlsx"))
End Function

Public Function Single_() As String
    Dim b As Workbook, c As Workbook
    Set b = Parted("one"): Set c = Copy_("one")
    With c.Worksheets(1)
        .Range("A1").Font.Bold = True: .Range("A2").Font.Italic = True: .Range("A3").Font.Underline = 2: .Range("A4").Font.Strikethrough = True: .Range("A5").Font.Size = 14
        .Range("A6").Font.Name = "Arial": .Range("A7").Font.Color = vbRed: .Range("A8").Interior.Color = vbYellow: .Range("A9").NumberFormat = "0.00": .Range("A10").HorizontalAlignment = -4108
        .Range("A11").WrapText = True: .Range("A12").Locked = False: .Range("B1").FormulaHidden = True: .Range("B2").Orientation = 45: .Range("B3").IndentLevel = 2
        .Range("B4").Font.Superscript = True: .Range("B5").ShrinkToFit = True: .Range("B6").VerticalAlignment = -4108: .Range("B7").Interior.Pattern = -4124
        .Range("B8:C10").Font.Bold = True: .Range("B9").Font.Bold = False
    End With
    c.Save: c.Close False
    b.Worksheets(1).Range("A1").Interior.Color = vbBlue: b.Worksheets(1).Range("A11").HorizontalAlignment = -4152
    b.MergeWorkbook Own("one-copy.xlsx"): Er
    Looks b.Worksheets(1), "A1:C12"
    b.Close False
    Single_ = Done
End Function

Public Function Lines_() As String
    Dim b As Workbook, c As Workbook
    Set b = Parted("lines"): Set c = Copy_("lines")
    With c.Worksheets(1)
        .Range("A1").Borders(9).LineStyle = 1
        .Range("A3:A4").Borders(7).Weight = -4138: .Range("A3:B3").Borders(8).Weight = -4138: .Range("B3:B4").Borders(10).Weight = -4138: .Range("A4:B4").Borders(9).Weight = -4138
        .Range("A6:C8").Borders(11).LineStyle = 1
        .Range("A10:C12").Borders(12).LineStyle = 1
        .Range("H2:I4").Borders.LineStyle = 1
        .Range("H6").Borders(5).LineStyle = 1
        .Range("E6:F8").Borders(7).LineStyle = -4142
        .Range("K2").Borders(8).LineStyle = -4119: .Range("K2").Borders(8).Color = vbRed
    End With
    c.Save: c.Close False
    b.Worksheets(1).Range("A1").Borders(8).LineStyle = 1
    b.MergeWorkbook Own("lines-copy.xlsx"): Er
    Looks b.Worksheets(1), "A1:C12": Looks b.Worksheets(1), "E6:F8": Looks b.Worksheets(1), "H2:I6": Looks b.Worksheets(1), "K2"
    b.Close False
    Lines_ = Done
End Function

' Where both gave the same cell a format, the workbook's own counts.
Public Function Both_() As String
    Dim b As Workbook, c As Workbook
    Set b = Parted("both"): Set c = Copy_("both")
    With c.Worksheets(1)
        .Range("A1").Font.Size = 14: .Range("A2:B3").Interior.Color = vbRed: .Range("A4").HorizontalAlignment = -4108: .Range("A4").WrapText = True: .Range("A5").NumberFormat = "0.00"
        .Range("C1").Borders(7).LineStyle = 1: .Range("C3").Borders(7).LineStyle = 1: .Range("A7").Font.Bold = True: .Range("A8").Value = 50: .Range("A8").Font.Italic = True
    End With
    c.Save: c.Close False
    With b.Worksheets(1)
        .Range("A1").Font.Size = 20: .Range("B3").Interior.Color = vbBlue: .Range("A4").HorizontalAlignment = -4152: .Range("A4").VerticalAlignment = -4108: .Range("A5").NumberFormat = "0%"
        .Range("C1").Borders(10).LineStyle = 1: .Range("C3").Borders(7).LineStyle = -4119: .Range("A7").Font.Bold = True: .Range("A7").Font.Bold = False: .Range("A8").Value = 60: .Range("A8").Font.Bold = True
        .Rows(2).Insert
    End With
    b.MergeWorkbook Own("both-copy.xlsx"): Er
    Looks b.Worksheets(1), "A1:C9": P b.Worksheets(1).Range("A9").Value
    b.Close False
    Both_ = Done
End Function

Public Function Before_() As String
    Dim b As Workbook, c As Workbook
    Set b = Parted("before"): Set c = Copy_("before")
    With c.Worksheets(1)
        .Range("E1").Font.Bold = False: .Range("F1").Interior.Pattern = -4142: .Range("E2").Font.Italic = True: .Range("E3").NumberFormat = "General"
        .Range("E4").HorizontalAlignment = 1: .Range("F4").WrapText = False: .Range("E6:F8").Borders.LineStyle = -4142: .Range("F2").ClearFormats
        .Range("A1").Style = "Normal": .Range("A2").Style = "Percent"
    End With
    c.Save: c.Close False
    b.Worksheets(1).Range("A1").Font.Bold = True
    b.MergeWorkbook Own("before-copy.xlsx"): Er
    Looks b.Worksheets(1), "A1:A2": Looks b.Worksheets(1), "E1:F4": Looks b.Worksheets(1), "E6:F8"
    b.Close False
    Before_ = Done
End Function

Public Function Whole_() As String
    Dim b As Workbook, c As Workbook
    Set b = Parted("whole"): Set c = Copy_("whole")
    With c.Worksheets(1)
        .Rows(3).Font.Bold = True: .Columns(3).Font.Italic = True: .Rows("5:6").NumberFormat = "0.00": .Columns("H:I").Interior.Color = vbGreen
    End With
    c.Save: c.Close False
    b.Worksheets(1).Columns(3).Interior.Color = vbYellow: b.Worksheets(1).Rows(4).Insert
    b.MergeWorkbook Own("whole-copy.xlsx"): Er
    Looks b.Worksheets(1), "B2:C8": Looks b.Worksheets(1), "H3:J3": Looks b.Worksheets(1), "H6": Looks b.Worksheets(1), "C50": Looks b.Worksheets(1), "L3": Looks b.Worksheets(1), "L7"
    b.Close False
    Whole_ = Done
End Function

Public Function Moved_() As String
    Dim b As Workbook, c As Workbook
    Set b = Parted("moved"): Set c = Copy_("moved")
    With c.Worksheets(1)
        .Range("A1").Value = 5: .Range("A1").Font.Bold = True: .Rows(2).Insert: .Range("A2:B3").Font.Italic = True: .Range("B3").Value = "x": .Rows(6).Delete: .Range("A6").Interior.Color = vbRed
        .Range("A7").Value = #1/2/2026#: .Range("A8").Font.Bold = True: .Rows(9).Insert
    End With
    c.Worksheets.Add After:=c.Worksheets(1): c.Worksheets(2).Range("A1").Font.Bold = True: c.Worksheets(2).Range("A1").Value = 7: c.Worksheets(2).Range("B2:C3").Interior.Color = vbRed
    c.Save: c.Close False
    b.Worksheets(1).Rows(5).Insert
    b.MergeWorkbook Own("moved-copy.xlsx"): Er
    Looks b.Worksheets(1), "A1:B11": Ps b.Worksheets.Count: Looks b.Worksheets(2), "A1:C3"
    b.Close False
    Moved_ = Done
End Function
