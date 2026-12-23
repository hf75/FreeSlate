' The styles Excel has itself and their names, the formats Find looks for, gradients as they begin, and characters counted.
'== Questions
Option Explicit

Public Function Styles_Of_Its_Own() As String
    Dim s As Style
    On Error Resume Next
    For Each s In ThisWorkbook.Styles
        If s.BuiltIn Then P s.Name & "|" & s.NameLocal & "|" & s.IncludeNumber & s.IncludeFont & s.IncludeAlignment & s.IncludeBorder & s.IncludePatterns & s.IncludeProtection: Er
    Next
    P ThisWorkbook.Styles("Hyperlink").Name: Er: P ThisWorkbook.Styles("Good").Name: Er: P ThisWorkbook.Styles("Gut").Name: Er: P ThisWorkbook.Styles("Prozent").Name: Er: P ThisWorkbook.Styles("Percent").NameLocal: Er
    P ThisWorkbook.Styles(47).Name: Er: P ThisWorkbook.Styles(48).Name: Er
    With ThisWorkbook.Styles("Gut")
        P TypeName(.Parent): Er: P .Borders(xlEdgeTop).LineStyle: Er: P .Borders(xlTop).LineStyle: Er: P .Borders.LineStyle: Er: P .Font.Color: Er: P .Font.Name: Er: P .Interior.Pattern: Er: P .HorizontalAlignment: Er: P .MergeCells: Er: P .IndentLevel: Er: P .Locked: Er: P .Orientation: Er: P .NumberFormatLocal: Er: P .AddIndent: Er: P .ReadingOrder: Er
        .IncludeNumber = True: P .IncludeNumber: Er: P .IncludeFont: Er: .IncludeFont = False: P .IncludeFont: Er: P .Font.Color: Er: .IncludeFont = True: .IncludeNumber = False
    End With
    P ThisWorkbook.Styles(ThisWorkbook.Styles.Count).Name: Er
    Styles_Of_Its_Own = Done()
End Function

Public Function Changed_Styles() As String
    Dim ws As Worksheet, s As Style, r As Range
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("A1:A3")
    Set s = ThisWorkbook.Styles.Add("Mine"): r.Style = "Mine": r.Cells(1).Font.Size = 20
    s.Font.Size = 9: s.IncludeFont = False: P r.Cells(1).Font.Size: Er: P r.Cells(2).Font.Size: Er: s.Font.Size = 8: P r.Cells(2).Font.Size: Er: P s.IncludeFont: Er
    s.Interior.Color = vbYellow: P r.Cells(2).Interior.Color: Er: s.IncludePatterns = False: P r.Cells(2).Interior.Color: Er
    s.WrapText = True: P r.WrapText: Er: s.Orientation = 45: P r.Orientation: Er: s.Locked = False: P r.Locked: Er: s.HorizontalAlignment = xlRight: s.IndentLevel = 2: P r.IndentLevel: Er: s.VerticalAlignment = xlTop: P r.VerticalAlignment: Er: s.NumberFormatLocal = "0,00": P r.NumberFormat: Er
    s.Borders.LineStyle = xlContinuous: P r.Cells(2).Borders(xlEdgeTop).LineStyle: Er: P s.Borders(xlLeft).LineStyle: Er: P s.Borders(xlEdgeLeft).LineStyle: Er: s.Borders(xlLeft).LineStyle = xlDouble: P r.Cells(2).Borders(xlEdgeLeft).LineStyle: Er: P s.Borders(xlDiagonalUp).LineStyle: Er
    P s.Value: Er: P s: Er: s.Delete: P s.Name: Er: P r.Cells(1).Font.Size: Er: P r.Cells(2).Font.Size: Er
    r.Style = "Prozent": P r.Style.Name: Er: P ThisWorkbook.Styles("Prozent").Delete: Er: P r.Style.Name: Er: P r.NumberFormat: Er
    P ThisWorkbook.Styles.Add("").Name: Er: P ThisWorkbook.Styles.Add("Gut").Name: Er: P ThisWorkbook.Styles.Add("Prozent").Name: Er: P ThisWorkbook.Styles.Add("Good").Name: Er: P ThisWorkbook.Styles("Good").BuiltIn: Er: ThisWorkbook.Styles("Good").Delete: Note
    r.Cells(1).Interior.Color = vbRed: Set s = ThisWorkbook.Styles.Add("Like", r.Cells(1)): P s.Interior.Color: Er: P s.IncludePatterns: Er: P s.IncludeNumber: Er: s.Delete
    Changed_Styles = Done()
End Function

Public Function What_Find_Looks_For() As String
    Dim ws As Worksheet, i As Variant
    On Error Resume Next
    Set ws = Fresh
    For Each i In Array(1, 2)
        With IIf(i = 1, Application.FindFormat, Application.ReplaceFormat)
            .Clear
            P TypeName(.Parent): Er: P .NumberFormat: Er: P .NumberFormatLocal: Er: P .HorizontalAlignment: Er: P .VerticalAlignment: Er: P .WrapText: Er: P .ShrinkToFit: Er: P .Orientation: Er: P .IndentLevel: Er: P .AddIndent: Er: P .Locked: Er: P .FormulaHidden: Er: P .MergeCells: Er
            P .Font.Bold: Er: P .Font.Name: Er: P .Font.Size: Er: P .Font.Color: Er: P .Font.ColorIndex: Er: P .Font.FontStyle: Er: P .Font.Underline: Er: P .Font.Superscript: Er: P .Font.ThemeColor: Er: P .Font.TintAndShade: Er
            P .Interior.Color: Er: P .Interior.ColorIndex: Er: P .Interior.Pattern: Er: P .Interior.PatternColor: Er: P .Interior.PatternColorIndex: Er: P .Interior.ThemeColor: Er: P .Interior.TintAndShade: Er: P TypeName(.Interior.Gradient): Er
            P .Borders.LineStyle: Er: P .Borders(xlLeft).LineStyle: Er: P .Borders(xlEdgeLeft).LineStyle: Er: P .Borders(xlLeft).Weight: Er: P .Borders(xlLeft).ColorIndex: Er: P .Borders(xlLeft).Color: Er
            .Font.Bold = True: P .Font.Bold: Er: P .Font.Italic: Er: P .Font.FontStyle: Er: .Font.Size = 12: P .Font.Size: Er: .NumberFormat = "0.00": P .NumberFormat: Er: P .NumberFormatLocal: Er: .Interior.Color = vbRed: P .Interior.Color: Er: P .Interior.Pattern: Er: P .Interior.ColorIndex: Er
            .Borders(xlLeft).LineStyle = xlContinuous: P .Borders(xlLeft).LineStyle: Er: P .Borders(xlTop).LineStyle: Er: .HorizontalAlignment = xlCenter: P .HorizontalAlignment: Er: P .IndentLevel: Er: .WrapText = True: P .WrapText: Er: .Locked = False: P .Locked: Er: .MergeCells = True: P .MergeCells: Er: .MergeCells = False: P .MergeCells: Er
            .Font.Bold = Null: P .Font.Bold: Er: .NumberFormat = Null: P .NumberFormat: Er
            .Clear: P .Font.Bold: Er: P .NumberFormat: Er: P .Interior.Color: Er: P .Borders(xlLeft).LineStyle: Er
        End With
    Next
    ws.Range("A1:A6").Value = "x": ws.Range("A2").Font.Bold = True: ws.Range("A3").Interior.Color = vbRed: ws.Range("A4").Borders(xlEdgeBottom).LineStyle = xlContinuous: ws.Range("A5").NumberFormat = "0.00": ws.Range("A6:B6").Merge
    With Application.FindFormat
        .Clear: .Font.Bold = True: P At(ws.Cells.Find("x", SearchFormat:=True)): Er
        .Clear: .Font.Bold = False: P At(ws.Cells.Find("x", SearchFormat:=True)): Er
        .Clear: .Interior.Color = vbRed: P At(ws.Cells.Find("x", SearchFormat:=True)): Er: .Interior.Pattern = xlGray25: P At(ws.Cells.Find("x", SearchFormat:=True)): Er
        .Clear: .Interior.Pattern = xlSolid: P At(ws.Cells.Find("x", SearchFormat:=True)): Er: .Clear: .Interior.ColorIndex = 3: P At(ws.Cells.Find("x", SearchFormat:=True)): Er: .Clear: .Interior.ColorIndex = xlNone: P At(ws.Cells.Find("x", SearchFormat:=True)): Er
        .Clear: .Borders(xlBottom).LineStyle = xlContinuous: P At(ws.Cells.Find("x", SearchFormat:=True)): Er: .Clear: .Borders(xlTop).LineStyle = xlContinuous: P At(ws.Cells.Find("x", SearchFormat:=True)): Er: .Clear: .Borders(xlBottom).LineStyle = xlDash: P At(ws.Cells.Find("x", SearchFormat:=True)): Er
        .Clear: .NumberFormat = "0.00": P At(ws.Cells.Find("x", SearchFormat:=True)): Er: .Clear: .NumberFormat = "General": P At(ws.Cells.Find("x", SearchFormat:=True)): Er: .Clear: .MergeCells = True: P At(ws.Cells.Find("x", SearchFormat:=True)): Er
        .Clear: .HorizontalAlignment = xlGeneral: P At(ws.Cells.Find("x", SearchFormat:=True)): Er: .Clear: .HorizontalAlignment = xlCenter: P At(ws.Cells.Find("x", SearchFormat:=True)): Er: .Clear: .Font.Color = 0: P At(ws.Cells.Find("x", SearchFormat:=True)): Er: .Clear: .Font.Name = "Arial": P At(ws.Cells.Find("x", SearchFormat:=True)): Er
        .Clear: .Font.Bold = True: .Interior.Color = vbRed: P At(ws.Cells.Find("x", SearchFormat:=True)): Er
        .Clear: .Font.Bold = True
    End With
    With Application.ReplaceFormat
        .Clear: .Borders(xlTop).LineStyle = xlContinuous: .Font.Italic = True: .Interior.Pattern = xlGray16
    End With
    P ws.Range("A1:A6").Replace("x", "y", SearchFormat:=True, ReplaceFormat:=True): Er: P Held(ws.Range("A1:A6")): Er: P ws.Range("A2").Borders(xlEdgeTop).LineStyle: Er: P ws.Range("A2").Borders(xlEdgeLeft).LineStyle: Er: P ws.Range("A2").Font.Italic: Er: P ws.Range("A2").Font.Bold: Er: P ws.Range("A2").Interior.Pattern: Er
    Application.ReplaceFormat.Clear: Application.ReplaceFormat.Interior.ColorIndex = xlNone: Application.FindFormat.Clear: Application.FindFormat.Interior.Color = vbRed: P ws.Range("A1:A6").Replace("", "", SearchFormat:=True, ReplaceFormat:=True): Er: P ws.Range("A3").Interior.ColorIndex: Er
    Set Application.FindFormat.Font = ws.Range("A2").Font: Er: P Application.FindFormat.Font.Bold: Er
    Application.FindFormat.Clear: Application.ReplaceFormat.Clear
    What_Find_Looks_For = Done()
End Function

Public Function As_They_Begin() As String
    Dim ws As Worksheet, r As Range, b As Border, i As Variant
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("A1")
    r.Interior.Pattern = xlPatternLinearGradient
    For i = 1 To 2: P r.Interior.Gradient.ColorStops(i).Position: Er: P r.Interior.Gradient.ColorStops(i).Color: Er: P r.Interior.Gradient.ColorStops(i).ThemeColor: Er: Next
    r.Clear: r.Interior.Color = vbRed: r.Interior.Pattern = xlPatternRectangularGradient
    For i = 1 To 2: P r.Interior.Gradient.ColorStops(i).Position: Er: P r.Interior.Gradient.ColorStops(i).Color: Er: P r.Interior.Gradient.ColorStops(i).ThemeColor: Er: Next
    P r.Interior.Gradient.RectangleTop: Er: P r.Interior.Gradient.RectangleBottom: Er: P r.Interior.Gradient.ColorStops.Add(0.5).Color: Er
    r.Interior.Pattern = xlSolid: P r.Interior.Color: Er: P r.Interior.ColorIndex: Er
    r.Interior.Pattern = xlPatternLinearGradient: r.Interior.Color = vbGreen: P r.Interior.Pattern: Er: P r.Interior.Color: Er
    r.Clear: r.Borders(xlEdgeLeft).LineStyle = xlContinuous: r.Borders(xlEdgeTop).LineStyle = xlDash: r.Borders(xlEdgeBottom).LineStyle = xlDot: r.Borders(xlEdgeRight).LineStyle = xlDouble: r.Borders(xlDiagonalDown).LineStyle = xlDashDot
    For Each b In r.Borders: P b.LineStyle: Er: Next
    For i = 1 To 6: P r.Borders(i).LineStyle: Er: Next
    For i = 1 To 4: r.Cells(1).Value = "Hello wide world": P i & " " & r.Characters(i, 2).Count & " " & r.Characters(1, i).Count & " " & r.Characters(i).Count & " " & r.Characters(10, i).Count & " " & r.Characters(17 - i, 9).Count & " " & r.Characters(30, i).Count: Er: Next
    P r.Characters(3, 0).Text: Er: P r.Characters(3, 0).Count: Er: P r.Characters(-3, 5).Text: Er: P r.Characters(3, -1).Text: Er: P r.Characters(17, 1).Insert(" now"): Er: P r.Value: Er: P r.Characters(100, 1).Insert("!"): Er: P r.Value: Er: P r.Characters(1, 5).Insert(""): Er: P r.Value: Er
    P r.Characters.Insert("New"): Er: P r.Value: Er: P r.Characters.Delete: Er: P r.Value: Er: P r.Characters.Count: Er: r.Characters.Text = "abc": Er: P r.Value: Er
    r.Value = "5": P r.Characters(1, 1).Text: Er: r.Value = "'5": P r.Characters(1, 1).Text: Er: P r.PrefixCharacter: Er: r.Characters(1, 1).Text = "7": Er: P r.Value: Er
    P r.Characters(1, 1).PhoneticCharacters: Er
    ws.Range("B1:B2").Value = "abc": ws.Range("B1:B2").Characters(1, 1).Text = "x": Er: P Held(ws.Range("B1:B2")): Er: P ws.Range("B1:B2").Characters.Count: Er
    ws.Protect: r.Characters(1, 1).Font.Bold = True: Er: r.Characters.Text = "x": Er: r.Font.Bold = True: Er: P r.Characters(1, 1).Font.Bold: Er: r.Interior.Color = 1: Er: r.Style = "Normal": Er: r.Borders.LineStyle = 1: Er: r.NumberFormat = "0": Er: r.WrapText = True: Er: r.ColumnWidth = 5: Er: r.RowHeight = 5: Er: r.EntireRow.Hidden = True: Er: r.Merge: Er: r.AutoFit: Er: r.Columns.AutoFit: Er: ws.Unprotect
    ws.Protect AllowFormattingCells:=True, AllowFormattingColumns:=True, AllowFormattingRows:=True: r.Font.Bold = True: Er: P r.Font.Bold: Er: r.ColumnWidth = 5: Er: r.RowHeight = 5: Er: r.EntireRow.Hidden = True: Er: r.Merge: Er: r.Locked = False: Er: ws.Unprotect
    As_They_Begin = Done()
End Function
