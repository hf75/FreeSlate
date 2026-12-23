' Macros as Excel records them: everything through Selection and ActiveCell.
'== Questions
Option Explicit

Private Sub Fill()
    ActiveSheet.Range("A1:D1").Value = Array("Region", "Q1", "Q2", "Sum")
    ActiveSheet.Range("A2:C2").Value = Array("North", 10, 20)
    ActiveSheet.Range("A3:C3").Value = Array("South", 5, 7)
    ActiveSheet.Range("A4:C4").Value = Array("West", 8, 1)
End Sub

Public Function Entering() As String
    On Error Resume Next
    Fresh
    Range("A1").Select
    ActiveCell.FormulaR1C1 = "Name"
    Range("B1").Select
    ActiveCell.FormulaR1C1 = "5"
    Range("B2").Select
    ActiveCell.FormulaR1C1 = "7.5"
    Range("B3").Select
    ActiveCell.FormulaR1C1 = "=SUM(R[-2]C:R[-1]C)"
    Range("B4").Select
    P ActiveCell.Address: Er: P Range("B3").Formula: Er: P Held(Range("A1:B3")): Er: P Range("B3").Value: Er
    Range("C1").Select
    ActiveCell.Formula2R1C1 = "=RC[-1]:R[2]C[-1]*2"
    P Range("C1").Formula2: Er: P Range("C3").Value: Er
    Range("D1").Select
    Selection.FormulaArray = "=SUM(RC[-2]:R[1]C[-2]*2)"
    P Range("D1").FormulaArray: Er: P ActiveCell.HasArray: Er
    ActiveCell.Offset(1, 0).Range("A1").Select
    P ActiveCell.Address: Er
    ActiveCell.Value = "x"
    ActiveCell.Offset(0, 1).Select
    ActiveCell.Offset(-1, -4).Range("A1:B2").Select
    P Selection.Address: Er: P ActiveCell.Address: Er
    Selection.ClearContents
    P Held(Range("A1:E3")): Er
    Entering = Done()
End Function

Public Function Formatting() As String
    On Error Resume Next
    Fresh
    Fill
    Range("A1:D1").Select
    Selection.Font.Bold = True
    With Selection.Font
        .Name = "Arial"
        .Size = 12
        .Strikethrough = False
        .Superscript = False
        .Subscript = False
        .OutlineFont = False
        .Shadow = False
        .Underline = xlUnderlineStyleNone
        .ThemeColor = xlThemeColorLight1
        .TintAndShade = 0
        .ThemeFont = xlThemeFontNone
    End With
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorAccent1
        .TintAndShade = 0.599993896298105
        .PatternTintAndShade = 0
    End With
    With Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlBottom
        .WrapText = False
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With
    Note
    Range("A1:D4").Select
    Selection.Borders(xlDiagonalDown).LineStyle = xlNone
    Selection.Borders(xlDiagonalUp).LineStyle = xlNone
    With Selection.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .ColorIndex = 0
        .TintAndShade = 0
        .Weight = xlThin
    End With
    With Selection.Borders(xlEdgeBottom)
        .LineStyle = xlDouble
        .ColorIndex = xlAutomatic
        .TintAndShade = 0
        .Weight = xlThick
    End With
    With Selection.Borders(xlInsideHorizontal)
        .LineStyle = xlContinuous
        .ColorIndex = xlAutomatic
        .TintAndShade = 0
        .Weight = xlHairline
    End With
    Selection.Borders(xlInsideVertical).LineStyle = xlNone
    Note
    P Range("A1").Font.Name: Er: P Range("B1").Font.Size: Er: P Range("B1").Interior.Color: Er: P Range("B1").Interior.TintAndShade: Er: P Range("C1").HorizontalAlignment: Er
    P Range("A2").Borders(xlEdgeLeft).LineStyle: Er: P Range("B2").Borders(xlEdgeLeft).LineStyle: Er: P Range("B4").Borders(xlEdgeBottom).LineStyle: Er: P Range("B4").Borders(xlEdgeBottom).Weight: Er: P Range("B2").Borders(xlEdgeBottom).Weight: Er: P Range("B3").Borders(xlEdgeTop).LineStyle: Er
    Columns("A:A").ColumnWidth = 14.5
    Columns("B:D").Select
    Selection.ColumnWidth = 7
    Rows("1:1").RowHeight = 24.75
    Range("B2:D4").Select
    Selection.NumberFormat = "#,##0.00"
    Selection.Style = "Comma"
    P Range("C2").Text: Er: P Range("C2").NumberFormat: Er: P Columns(3).ColumnWidth: Er: P Rows(1).RowHeight: Er
    Range("F1:G2").Select
    With Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
        .MergeCells = True
    End With
    P Range("F1").MergeArea.Address: Er: P Selection.MergeCells: Er
    Selection.UnMerge
    P Range("F1").MergeCells: Er: P Selection.WrapText: Er
    Formatting = Done()
End Function

Public Function Editing() As String
    On Error Resume Next
    Fresh
    Fill
    Range("D2").Select
    ActiveCell.FormulaR1C1 = "=SUM(RC[-2]:RC[-1])"
    Selection.AutoFill Destination:=Range("D2:D4"), Type:=xlFillDefault
    Range("D2:D4").Select
    P Held(Range("D2:D4")): Er
    Range("A5").Select
    ActiveCell.FormulaR1C1 = "Total"
    Range("B5").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "=SUM(R[-3]C:R[-1]C)"
    Range("B5").Select
    Selection.AutoFill Destination:=Range("B5:D5"), Type:=xlFillDefault
    P Held(Range("A5:D5")): Er: P Range("D5").Value: Er
    Rows("3:3").Select
    Selection.Insert Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove
    P Selection.Address: Er: P Held(Range("A1:D6")): Er
    Selection.Delete Shift:=xlUp
    P Selection.Address: Er: P Range("B5").Formula: Er
    Columns("B:B").Select
    Selection.Insert Shift:=xlToRight, CopyOrigin:=xlFormatFromLeftOrAbove
    P Range("E5").Formula: Er
    Selection.Delete Shift:=xlToLeft
    Range("A1").Select
    Range(Selection, Selection.End(xlToRight)).Select
    P Selection.Address: Er
    Range(Selection, Selection.End(xlDown)).Select
    P Selection.Address: Er: P ActiveCell.Address: Er
    ActiveCell.CurrentRegion.Select
    P Selection.Address: Er
    Selection.Copy Destination:=Range("H1")
    P Held(Range("H1:K5")): Er
    Range("H1:K5").Select
    Range("K5").Activate
    P Selection.Address: Er: P ActiveCell.Address: Er
    Selection.Delete Shift:=xlToLeft
    P Held(Range("H1:K2")): Er
    Cells.Replace What:="North", Replacement:="Nord", LookAt:=xlPart, SearchOrder:=xlByRows, MatchCase:=False, SearchFormat:=False, ReplaceFormat:=False, FormulaVersion:=xlReplaceFormula2
    P Range("A2").Value: Er
    Cells.Find(What:="west", After:=ActiveCell, LookIn:=xlFormulas2, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False, SearchFormat:=False).Activate
    P ActiveCell.Address: Er: P Selection.Address: Er
    Cells.FindNext(After:=ActiveCell).Activate
    P ActiveCell.Address: Er
    Range("B2:B4").Select
    Selection.Cut Destination:=Range("F2:F4")
    P Held(Range("B2:F4")): Er: P Selection.Address: Er
    Editing = Done()
End Function

Public Function Selecting() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    Fill
    P Range("B2:C4").Select: Er: P Selection.Address: Er: P ActiveCell.Address: Er
    P Range("C3").Activate: Er: P Selection.Address: Er: P ActiveCell.Address: Er
    P Range("E9").Activate: Er: P Selection.Address: Er
    P Range("A1,C3:D4,F6").Select: Er: P Selection.Address: Er: P Selection.Areas.Count: Er: P ActiveCell.Address: Er
    Range("D4").Activate: P ActiveCell.Address: Er: P Selection.Address: Er
    Rows("2:3").Select: P Selection.Address: Er: P ActiveCell.Address: Er: P Selection.Rows.Count: Er
    Columns("C").Select: P Selection.Address: Er: Cells.Select: P Selection.Address: Er: P ActiveCell.Address: Er
    Range("B2").Select: Selection.Resize(2, 2).Select: P Selection.Address: Er
    Selection.Offset(1, 1).Select: P Selection.Address: Er
    ActiveCell.Range("B2").Select: P ActiveCell.Address: Er
    ActiveCell.EntireRow.Select: P Selection.Address: Er: P ActiveCell.Address: Er
    ActiveCell.End(xlUp).Select: P ActiveCell.Address: Er
    ActiveCell.SpecialCells(xlLastCell).Select: P ActiveCell.Address: Er
    ActiveCell.Next.Select: P ActiveCell.Address: Er: ActiveCell.Previous.Select: P ActiveCell.Address: Er
    P ThisWorkbook.Worksheets("Sheet1").Range("A1").Select: Er: P ThisWorkbook.Worksheets("Sheet1").Range("A1").Activate: Er
    Application.Goto ws.Range("B7"), True: Note: P ActiveCell.Address: Er: P ActiveWindow.ScrollRow: Er
    Application.Goto Reference:="R3C4": Note: P ActiveCell.Address: Er
    Application.Goto ThisWorkbook.Worksheets("Sheet1").Range("C3"): Note: P ActiveSheet.Name & ActiveCell.Address: Er
    ws.Activate: P ActiveCell.Address: Er
    P TypeName(Selection): Er: P Selection.Parent.Name: Er: P Selection.Worksheet.Name: Er
    Range("B2:D3").Select: P Range("B2:D3").Show: Er
    ActiveCell.Value = 5: P Range("B2").Value: Er: Selection.Value = 6: P Held(Range("B2:D3")): Er
    Selection(1).Value = 1: Selection(2, 2).Value = 2: P Held(Range("B2:D3")): Er
    P Selection.Cells(5).Address: Er: P Selection.Item(1, 3).Address: Er: P ActiveCell.Row & "/" & ActiveCell.Column: Er
    P ActiveWindow.RangeSelection.Address: Er: P ActiveWindow.ActiveCell.Address: Er: P ActiveWindow.Selection.Address: Er: P ActiveWindow.VisibleRange.Row: Er
    Selecting = Done()
End Function

' Ways through a sheet one meets in older macros: cell by cell with the selection moving along.
Public Function Walking() As String
    Dim n As Long, s As String
    On Error Resume Next
    Fresh
    Fill
    Range("A2").Select
    Do Until IsEmpty(ActiveCell.Value)
        ActiveCell.Offset(0, 3).FormulaR1C1 = "=RC[-2]+RC[-1]"
        If ActiveCell.Offset(0, 3).Value > 12 Then ActiveCell.Offset(0, 3).Interior.ColorIndex = 6
        n = n + 1
        ActiveCell.Offset(1, 0).Select
    Loop
    P n: Er: P ActiveCell.Address: Er: P Held(Range("D2:D4")): Er: P Range("D2").Interior.ColorIndex: Er: P Range("D4").Interior.ColorIndex: Er
    Range("A65536").End(xlUp).Offset(1, 0).Select
    P ActiveCell.Address: Er
    Selection.Value = "East"
    ActiveCell.Offset(0, 1).Range("A1:B1").Value = Array(1, 2)
    ActiveCell.EntireRow.Select
    Selection.Font.Italic = True
    P Range("B5").Font.Italic: Er: P Held(Range("A5:C5")): Er
    Range("A1").Select
    While ActiveCell.Value <> ""
        s = s & ActiveCell.Value & ","
        ActiveCell.Offset(1).Select
    Wend
    P s: Er
    Cells(ActiveCell.Row - 1, ActiveCell.Column).Select
    Selection.EntireRow.Delete
    P ActiveCell.Address: Er: P Cells(Rows.Count, 1).End(xlUp).Row: Er
    Range("A1").Select
    Selection.CurrentRegion.Select
    P Selection.Rows.Count & "x" & Selection.Columns.Count: Er
    Selection.Sort Key1:=Range("B2"), Order1:=xlDescending, Header:=xlGuess, OrderCustom:=1, MatchCase:=False, Orientation:=xlTopToBottom, DataOption1:=xlSortNormal
    P Held(Range("A1:B4")): Er
    Selection.AutoFilter
    Selection.AutoFilter Field:=1, Criteria1:="West"
    P Range("A1:A4").SpecialCells(xlCellTypeVisible).Address: Er
    Selection.AutoFilter
    P ActiveSheet.AutoFilterMode: Er
    Walking = Done()
End Function
