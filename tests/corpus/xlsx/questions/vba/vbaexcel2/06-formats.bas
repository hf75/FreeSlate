' How cells look: numbers, alignment, fonts, fills, borders, styles; Null where cells differ.
'== Questions
Option Explicit

Public Function Fonts() As String
    Dim ws As Worksheet, r As Range, v As Variant
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("B2:C3")
    With r.Font
        P .Name: Er: P .Size: Er: P .Bold: Er: P .Italic: Er: P .Underline: Er: P .Strikethrough: Er: P .Color: Er: P .ColorIndex: Er: P .ThemeColor: Er: P .TintAndShade: Er: P .Subscript: Er: P .Superscript: Er: P .FontStyle: Er: P .Background: Er: P .OutlineFont: Er: P .Shadow: Er: P .ThemeFont: Er
        P TypeName(.Parent): Er: P .Parent.Address: Er: P TypeName(.Application): Er
        .Bold = True: P .Bold: Er: P .FontStyle: Er: P ws.Range("A1:C3").Font.Bold: Er
        .Bold = False: P .Bold: Er: .Bold = 1: P .Bold: Er: .Bold = 0: P .Bold: Er: .Bold = "True": P .Bold: Er: .Bold = "x": P .Bold: Er: .Bold = Null: P .Bold: Er
        .Italic = True: P .Italic: Er: P .FontStyle: Er
        .Underline = xlUnderlineStyleSingle: P .Underline: Er: .Underline = True: P .Underline: Er: .Underline = False: P .Underline: Er: .Underline = xlUnderlineStyleDoubleAccounting: P .Underline: Er: .Underline = 77: P .Underline: Er: .Underline = xlUnderlineStyleNone: P .Underline: Er
        .Size = 12.4: P .Size: Er: .Size = 12.6: P .Size: Er: .Size = 0: P .Size: Er: .Size = 410: P .Size: Er: .Size = 409: P .Size: Er: .Size = "14": P .Size: Er: .Size = "x": P .Size: Er
        .Name = "Arial": P .Name: Er: .Name = "No Such Font": P .Name: Er: .Name = "": P .Name: Er
        .Color = vbRed: P .Color: Er: P .ColorIndex: Er: P .ThemeColor: Er: P .TintAndShade: Er
        .ColorIndex = 5: P .Color: Er: P .ColorIndex: Er: .ColorIndex = xlColorIndexAutomatic: P .Color: Er: P .ColorIndex: Er: .ColorIndex = 57: P .ColorIndex: Er: .ColorIndex = 0: P .ColorIndex: Er: .ColorIndex = xlNone: P .ColorIndex: Er
        .ThemeColor = xlThemeColorAccent1: P .Color: Er: P .ThemeColor: Er: P .ColorIndex: Er: P .TintAndShade: Er
        .TintAndShade = 0.4: P .TintAndShade: Er: P .Color: Er: .TintAndShade = -0.25: P .TintAndShade: Er: P .Color: Er: .TintAndShade = 2: P .TintAndShade: Er
        .ThemeColor = 13: P .ThemeColor: Er: .ThemeColor = xlThemeColorDark1: P .Color: Er: P .ThemeColor: Er: P .TintAndShade: Er
        .Color = -5: P .Color: Er: .Color = 16777216: P .Color: Er: .Color = RGB(1, 2, 3): P .Color: Er: P .ColorIndex: Er: .Color = "255": P .Color: Er
        .Strikethrough = True: P .Strikethrough: Er: .Superscript = True: P .Superscript: Er: P .Subscript: Er: .Subscript = True: P .Superscript: Er: P .Subscript: Er: .Subscript = False: P .Subscript: Er
        .FontStyle = "Bold Italic": P .Bold: Er: P .Italic: Er: P .FontStyle: Er: .FontStyle = "Fett": P .Bold: Er: P .Italic: Er: .FontStyle = "Regular": P .Bold: Er: P .FontStyle: Er: .FontStyle = "Standard": P .FontStyle: Er: .FontStyle = "x": P .FontStyle: Er
        .ThemeFont = xlThemeFontMajor: P .Name: Er: P .ThemeFont: Er: .ThemeFont = xlThemeFontMinor: P .Name: Er: P .ThemeFont: Er: .Name = "Arial": P .ThemeFont: Er
    End With
    ws.Range("E1").Font.Size = 20: P ws.Range("E1").RowHeight: Er
    ws.Range("E1:E2").Font.Name = "Arial": ws.Range("E2").Font.Size = 9
    With ws.Range("E1:E2").Font
        P .Size: Er: P .Name: Er: P .Color: Er: P .FontStyle: Er
        ws.Range("E1").Font.Color = vbBlue: P .Color: Er: P .ColorIndex: Er: P .TintAndShade: Er: P .ThemeColor: Er
        ws.Range("E1").Font.Name = "Courier New": P .Name: Er
        ws.Range("E1").Font.Italic = True: P .FontStyle: Er: P .Underline: Er
        ws.Range("E1").Font.Underline = 2: P .Underline: Er
    End With
    P ws.Range("E1,E3").Font.Size: Er: ws.Range("G1,I1").Font.Bold = True: P ws.Range("G1:I1").Font.Bold: Er: P ws.Range("H1").Font.Bold: Er
    ws.Cells.Font.Size = 9: P ws.Range("Z99").Font.Size: Er: P ws.Cells.Font.Size: Er: P ws.Range("Z99").RowHeight: Er: ws.Columns(3).Font.Bold = True: P ws.Range("C500").Font.Bold: Er: P ws.Range("C:D").Font.Bold: Er
    P (ws.Range("A1").Font Is ws.Range("A1").Font): Er
    Fonts = Done()
End Function

Public Function Interiors() As String
    Dim ws As Worksheet, r As Range, i As Variant
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("B2:C3")
    With r.Interior
        P .Color: Er: P .ColorIndex: Er: P .Pattern: Er: P .PatternColor: Er: P .PatternColorIndex: Er: P .ThemeColor: Er: P .TintAndShade: Er: P .PatternThemeColor: Er: P .PatternTintAndShade: Er: P .InvertIfNegative: Er: P .Gradient: Er: P TypeName(.Parent): Er
        .Color = vbYellow: P .Color: Er: P .ColorIndex: Er: P .Pattern: Er: P .PatternColor: Er: P .PatternColorIndex: Er: P .ThemeColor: Er
        P ws.Range("A1:C3").Interior.Color: Er: P ws.Range("A1:C3").Interior.ColorIndex: Er: P ws.Range("A1:C3").Interior.Pattern: Er
        .ColorIndex = 3: P .Color: Er: P .ColorIndex: Er: .ColorIndex = xlNone: P .Color: Er: P .ColorIndex: Er: P .Pattern: Er: .ColorIndex = xlColorIndexAutomatic: P .Color: Er: P .ColorIndex: Er: P .Pattern: Er: .ColorIndex = 0: P .ColorIndex: Er: .ColorIndex = 99: P .ColorIndex: Er
        .Pattern = xlGray25: P .Pattern: Er: P .Color: Er: P .ColorIndex: Er: P .PatternColor: Er: P .PatternColorIndex: Er
        .PatternColor = vbBlue: P .PatternColor: Er: P .PatternColorIndex: Er: .PatternColorIndex = 4: P .PatternColor: Er: .PatternColorIndex = xlAutomatic: P .PatternColor: Er: P .PatternColorIndex: Er
        .Color = vbGreen: P .Pattern: Er: P .Color: Er
        .Pattern = xlSolid: P .Color: Er: P .PatternColorIndex: Er: .Pattern = xlNone: P .Color: Er: P .ColorIndex: Er: P .Pattern: Er: .Pattern = xlSolid: P .Color: Er: P .ColorIndex: Er: .Pattern = 5: P .Pattern: Er: .Pattern = 9999: P .Pattern: Er
        .Pattern = xlNone: .ThemeColor = xlThemeColorAccent2: P .Color: Er: P .ThemeColor: Er: P .Pattern: Er: P .TintAndShade: Er: .TintAndShade = 0.599993896298105: P .Color: Er: P .TintAndShade: Er: P .ColorIndex: Er
        .TintAndShade = 0: .Color = 65535: .TintAndShade = 0.5: P .Color: Er: P .TintAndShade: Er
        .PatternTintAndShade = 0: P .PatternTintAndShade: Er
        .Pattern = xlPatternLinearGradient: P .Pattern: Er: P TypeName(.Gradient): Er: P .Gradient.Degree: Er: P .Gradient.ColorStops.Count: Er
        .Gradient.Degree = 45: P .Gradient.Degree: Er: .Gradient.ColorStops.Clear: P .Gradient.ColorStops.Count: Er
        P TypeName(.Gradient.ColorStops.Add(0)): Er: .Gradient.ColorStops(1).Color = vbRed: .Gradient.ColorStops.Add(1).Color = vbBlue: P .Gradient.ColorStops.Count: Er
        P .Gradient.ColorStops(1).Color: Er: P .Gradient.ColorStops(1).Position: Er: P .Gradient.ColorStops(2).Color: Er: P .Gradient.ColorStops(2).Position: Er: P .Gradient.ColorStops(3).Color: Er: P .Gradient.ColorStops(1).ThemeColor: Er: P .Gradient.ColorStops(1).TintAndShade: Er
        P .Color: Er
        .Pattern = xlPatternRectangularGradient: P TypeName(.Gradient): Er: P .Gradient.RectangleLeft: Er: P .Gradient.RectangleRight: Er: .Gradient.RectangleLeft = 0.5: P .Gradient.RectangleLeft: Er: P .Gradient.ColorStops.Count: Er
    End With
    ws.Range("A1").Interior.ColorIndex = 1
    For i = 1 To 56
        ws.Range("A1").Interior.ColorIndex = i
        P ws.Range("A1").Interior.Color: Er
    Next
    ws.Range("A1").Interior.Color = RGB(200, 100, 50): P ws.Range("A1").Interior.ColorIndex: Er
    ws.Range("A1").Interior.Color = RGB(250, 250, 250): P ws.Range("A1").Interior.ColorIndex: Er
    ws.Range("A1").Interior.Color = 0: P ws.Range("A1").Interior.ColorIndex: Er
    For i = 0 To 13
        ws.Range("A1").Interior.ThemeColor = i
        Note
        P ws.Range("A1").Interior.Color: Er
        P ws.Range("A1").Interior.ThemeColor: Er
    Next
    Interiors = Done()
End Function

Private Function B4(r As Range) As String
    Dim i As Variant
    For Each i In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideVertical, xlInsideHorizontal, xlDiagonalDown, xlDiagonalUp)
        B4 = B4 & Show(r.Borders(i).LineStyle) & "/" & Show(r.Borders(i).Weight) & "/" & Show(r.Borders(i).ColorIndex) & " "
    Next
End Function

Public Function Borders_() As String
    Dim ws As Worksheet, r As Range, b As Border, i As Variant
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("B2:D4")
    P B4(r): Er: P r.Borders.LineStyle: Er: P r.Borders.Weight: Er: P r.Borders.ColorIndex: Er: P r.Borders.Color: Er: P r.Borders.Count: Er: P r.Borders.Value: Er: P TypeName(r.Borders): Er: P TypeName(r.Borders(xlEdgeTop)): Er
    r.Borders.LineStyle = xlContinuous: P B4(r): Er: P r.Borders.LineStyle: Er: P r.Borders.Weight: Er: P r.Borders.Color: Er: P r.Borders(xlEdgeTop).Color: Er
    P B4(ws.Range("B1")): Er: P B4(ws.Range("A2")): Er: P B4(ws.Range("C3")): Er
    r.Borders.Weight = xlThick: P B4(r): Er
    r.Borders(xlInsideVertical).LineStyle = xlNone: P B4(r): Er: P r.Borders.LineStyle: Er: P r.Borders.Weight: Er
    r.Borders(xlEdgeBottom).LineStyle = xlDouble: P r.Borders(xlEdgeBottom).Weight: Er: P B4(ws.Range("C4")): Er
    r.Borders(xlEdgeBottom).Weight = xlHairline: P r.Borders(xlEdgeBottom).LineStyle: Er
    r.Borders(xlEdgeTop).Color = vbRed: P r.Borders(xlEdgeTop).Color: Er: P r.Borders(xlEdgeTop).ColorIndex: Er
    r.Borders(xlEdgeTop).ThemeColor = 5: P r.Borders(xlEdgeTop).Color: Er: P r.Borders(xlEdgeTop).ThemeColor: Er: r.Borders(xlEdgeTop).TintAndShade = 0.5: P r.Borders(xlEdgeTop).TintAndShade: Er
    r.Borders.LineStyle = xlNone: P B4(r): Er
    r.Borders.LineStyle = xlLineStyleNone: r.Borders(xlEdgeLeft).Weight = xlMedium: P B4(r): Er
    r.Borders(xlEdgeLeft).LineStyle = False: P B4(r): Er: r.Borders(xlEdgeLeft).LineStyle = True: P B4(r): Er
    For Each i In Array(xlContinuous, xlDash, xlDashDot, xlDashDotDot, xlDot, xlDouble, xlSlantDashDot, xlLineStyleNone, 99)
        r.Borders(xlEdgeLeft).LineStyle = xlNone: r.Borders(xlEdgeLeft).LineStyle = i: Note: P i & " " & r.Borders(xlEdgeLeft).LineStyle & " " & r.Borders(xlEdgeLeft).Weight: Er
        r.Borders(xlEdgeLeft).Weight = xlMedium: Note: P i & " " & r.Borders(xlEdgeLeft).LineStyle & " " & r.Borders(xlEdgeLeft).Weight: Er
        r.Borders(xlEdgeLeft).Weight = xlHairline: Note: P i & " " & r.Borders(xlEdgeLeft).LineStyle & " " & r.Borders(xlEdgeLeft).Weight: Er
    Next
    ws.Cells.Clear: r.Borders(xlDiagonalDown).LineStyle = xlContinuous: P B4(r): Er: P r.Borders.LineStyle: Er: r.Borders(xlDiagonalUp).Weight = xlThick: P B4(r): Er
    ws.Cells.Clear: P r.BorderAround(xlContinuous, xlMedium): Er: P B4(r): Er
    ws.Cells.Clear: P r.BorderAround(Weight:=xlThick, ColorIndex:=3): Er: P B4(r): Er
    ws.Cells.Clear: P r.BorderAround(xlDash, , , vbBlue): Er: P B4(r): Er: P r.Borders(xlEdgeTop).Color: Er
    ws.Cells.Clear: P r.BorderAround(LineStyle:=xlContinuous, Weight:=xlThin, ColorIndex:=xlColorIndexAutomatic, Color:=vbRed): Er: P r.Borders(xlEdgeTop).Color: Er
    ws.Cells.Clear: P r.BorderAround(): Er: P B4(r): Er
    ws.Cells.Clear: r.Borders(1).LineStyle = 1: P B4(r): Er: ws.Cells.Clear: r.Borders(2).LineStyle = 1: P B4(r): Er: ws.Cells.Clear: r.Borders(3).LineStyle = 1: P B4(r): Er: ws.Cells.Clear: r.Borders(4).LineStyle = 1: P B4(r): Er
    P r.Borders(0).LineStyle: Er: P r.Borders(13).LineStyle: Er: P r.Borders(xlLeft).LineStyle: Er
    ws.Cells.Clear: ws.Range("C3").Borders(xlEdgeLeft).LineStyle = 1: P B4(ws.Range("B3")): Er: P B4(r): Er
    ws.Range("C3").Borders(xlEdgeLeft).LineStyle = xlNone: P B4(ws.Range("B3")): Er
    ws.Range("B3").Borders(xlEdgeRight).LineStyle = 1: ws.Range("C3").Borders(xlEdgeLeft).LineStyle = xlNone: P B4(ws.Range("B3")): Er
    ws.Cells.Clear: r.Borders(xlEdgeTop).LineStyle = 1: r.Borders(xlEdgeTop).Weight = xlMedium: ws.Range("B2").Borders(xlEdgeTop).Weight = xlThin: P r.Borders(xlEdgeTop).Weight: Er: P r.Borders(xlEdgeTop).LineStyle: Er
    ws.Cells.Clear: r.Borders.Color = vbRed: P B4(r): Er: r.Borders.ColorIndex = 5: P B4(r): Er
    Set b = r.Borders(xlEdgeTop): b.LineStyle = xlDash: P r.Borders(xlEdgeTop).LineStyle: Er: P b.Parent.Address: Er
    For Each i In ws.Range("A1").Borders
        P i.LineStyle: Er
    Next
    Borders_ = Done()
End Function

Public Function Number_Formats() As String
    Dim ws As Worksheet, r As Range, v As Variant
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("A1"): r.Value = 1234.567
    P r.NumberFormat: Er: P r.NumberFormatLocal: Er
    For Each v In Array("0.00", "#,##0", "@", "General", "GENERAL", "general", "", "m/d/yyyy", "dd.mm.yyyy", "yyyy-mm-dd", "mmmm", "h:mm:ss", "[Red]0;[Blue]-0", """x""0", "$#,##0.00", "0%", "0,00", "Standard", "TT.MM.JJJJ", "[$-407]d. mmmm yyyy", "?/?", "[>100]0;0.0", "0;0;0;@", "0;0;0;0;0", "[x]", "\", """", "abc", "#", "_-* #,##0.00 _x_-", "mm/dd/yy", "m/d/yy", "m/d/yyyy h:mm", "$#,##0_);($#,##0)", "0.0""%""", "[$-F800]dddd, mmmm dd, yyyy", "[h]:mm", "0E+0", "0.00E+00", "0.00;[Red]-0.00", "x", "e", "AM/PM", "0*", "*x0", "#,##0,", "[Color5]0", "[$" & ChrW(8364) & "-407] 0", 5, True)
        r.NumberFormat = "General": r.NumberFormat = v: Note
        P v & " > " & r.NumberFormat & " | " & r.NumberFormatLocal & " | " & r.Text: Er
    Next
    For Each v In Array("0,00", "#.##0", "Standard", "TT.MM.JJJJ", "T. MMMM JJJJ", "hh:mm", "0,00 ""x""", "[Rot]0", "0.00", "General", "MM.JJ", "@", "#.##0,00;[Rot]-#.##0,00", "dd.mm.yyyy", "h:mm:ss", "JJJJ")
        r.NumberFormat = "General": r.NumberFormatLocal = v: Note
        P v & " > " & r.NumberFormat & " | " & r.NumberFormatLocal & " | " & r.Text: Er
    Next
    ws.Range("A1:B1").NumberFormat = "0": P ws.Range("A1:B1").NumberFormat: Er: P ws.Range("A1:C1").NumberFormat: Er: P ws.Range("A1:C1").NumberFormatLocal: Er
    ws.Range("A3").Value = 37623: ws.Range("A3").NumberFormat = "m/d/yyyy": P ws.Range("A3").Text: Er: ws.Range("A3").NumberFormat = "dd/mm/yyyy": P ws.Range("A3").Text: Er: ws.Range("A3").NumberFormat = "yyyy": P ws.Range("A3").Text: Er
    ws.Range("A3").NumberFormat = ";;;": P ws.Range("A3").Text: Er: ws.Range("A3").Value = 0: ws.Range("A3").NumberFormat = "0;-0;""none""": P ws.Range("A3").Text: Er
    ws.Range("A4").Value = "abc": ws.Range("A4").NumberFormat = "0;0;0;""<""@"">""": P ws.Range("A4").Text: Er
    Number_Formats = Done()
End Function

Public Function Alignments() As String
    Dim ws As Worksheet, r As Range, v As Variant
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("B2:C3")
    With r
        P .HorizontalAlignment: Er: P .VerticalAlignment: Er: P .WrapText: Er: P .Orientation: Er: P .IndentLevel: Er: P .ShrinkToFit: Er: P .ReadingOrder: Er: P .AddIndent: Er: P .MergeCells: Er: P .Locked: Er: P .FormulaHidden: Er
        For Each v In Array(xlLeft, xlRight, xlCenter, xlGeneral, xlFill, xlJustify, xlCenterAcrossSelection, xlDistributed, 1, 2, 3, 4, 5, 6, 7, 8, xlTop, 99, "x")
            .HorizontalAlignment = v: Note: P v & " " & .HorizontalAlignment: Er
        Next
        For Each v In Array(xlTop, xlBottom, xlCenter, xlJustify, xlDistributed, 1, 2, 3, 4, 5, 6, xlLeft, 99)
            .VerticalAlignment = v: Note: P v & " " & .VerticalAlignment: Er
        Next
        For Each v In Array(xlHorizontal, xlVertical, xlUpward, xlDownward, 0, 45, -45, 90, -90, 91, -91, 30.5, 255, "x")
            .Orientation = v: Note: P v & " " & .Orientation: Er
        Next
        .Orientation = 0
        .HorizontalAlignment = xlGeneral: .IndentLevel = 2: P .IndentLevel: Er: P .HorizontalAlignment: Er: .InsertIndent 1: P .IndentLevel: Er: .InsertIndent -5: P .IndentLevel: Er: .InsertIndent -3: P .IndentLevel: Er: .IndentLevel = 15: P .IndentLevel: Er: .IndentLevel = 16: P .IndentLevel: Er: .IndentLevel = 250: P .IndentLevel: Er: .IndentLevel = 251: P .IndentLevel: Er: .IndentLevel = -1: P .IndentLevel: Er: .IndentLevel = 0: P .HorizontalAlignment: Er
        .WrapText = True: P .WrapText: Er: P ws.Range("A1:C3").WrapText: Er: .WrapText = False: .ShrinkToFit = True: P .ShrinkToFit: Er: .WrapText = True: P .ShrinkToFit: Er: P .WrapText: Er
        .ReadingOrder = xlRTL: P .ReadingOrder: Er: .ReadingOrder = xlContext: P .ReadingOrder: Er: P ws.Range("A1:C3").ReadingOrder: Er
        .Locked = False: P .Locked: Er: P ws.Range("A1:C3").Locked: Er: .FormulaHidden = True: P .FormulaHidden: Er
        .AddIndent = True: P .AddIndent: Er
        ws.Range("B2").HorizontalAlignment = xlLeft: P .HorizontalAlignment: Er: ws.Range("B2").VerticalAlignment = xlTop: P .VerticalAlignment: Er: ws.Range("B2").Orientation = 10: P .Orientation: Er: ws.Range("B2").IndentLevel = 1: P .IndentLevel: Er
    End With
    Alignments = Done()
End Function

Public Function Sizes() As String
    Dim ws As Worksheet, r As Range, v As Variant
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("B2:C3")
    For Each v In Array(0, 1, 5, 8.43, 10, 10.71, 12.5, 20.333, 100, 255, 256, -1, "15", "x", Empty)
        ws.Range("B1").ColumnWidth = 10: ws.Range("B1").ColumnWidth = v: Note: P v & " " & ws.Range("B1").ColumnWidth & " " & ws.Range("B1").Width & " " & ws.Columns(2).Hidden: Er
    Next
    For Each v In Array(0, 1, 5, 12.75, 13, 15, 15.1, 20.3, 100, 409, 409.5, 410, -1, "15", "x")
        ws.Range("A2").RowHeight = 15: ws.Range("A2").RowHeight = v: Note: P v & " " & ws.Range("A2").RowHeight & " " & ws.Range("A2").Height & " " & ws.Rows(2).Hidden: Er
    Next
    r.EntireColumn.ColumnWidth = 12: P r.ColumnWidth: Er: ws.Columns("C").ColumnWidth = 5: P r.ColumnWidth: Er: P r.UseStandardWidth: Er: P ws.Range("H1").UseStandardWidth: Er: r.UseStandardWidth = True: P r.ColumnWidth: Er: P r.UseStandardWidth: Er
    r.RowHeight = 30: P r.RowHeight: Er: P r.UseStandardHeight: Er: r.UseStandardHeight = True: P r.RowHeight: Er: P ws.Range("H9").UseStandardHeight: Er
    P r.EntireColumn.Hidden: Er: r.EntireColumn.Hidden = True: P r.EntireColumn.Hidden: Er: P ws.Columns("A:B").Hidden: Er: P r.ColumnWidth: Er: P r.Hidden: Er: r.Hidden = True: Note: r.EntireColumn.Hidden = False: P r.ColumnWidth: Er
    r.EntireRow.Hidden = True: P ws.Rows(2).Hidden: Er: P ws.Range("2:4").Hidden: Er: P r.RowHeight: Er: P r.Height: Er: ws.Rows.Hidden = False: P ws.Rows(2).Hidden: Er
    ws.Columns(2).ColumnWidth = 0: P ws.Columns(2).Hidden: Er: ws.Columns(2).Hidden = False: P ws.Columns(2).ColumnWidth: Er
    ws.StandardWidth = 15: P ws.Range("H1").ColumnWidth: Er: P ws.Range("B1").ColumnWidth: Er
    ws.Range("H1").Value = "A fairly long text to fit": P ws.Columns("H").AutoFit: Er: P ws.Columns("H").ColumnWidth > 15: Er: P ws.Range("H1").AutoFit: Er: P ws.Range("H1").Columns.AutoFit: Er: P ws.Range("H1").EntireColumn.AutoFit: Er: P ws.Rows(1).AutoFit: Er: P ws.Range("H1:H2").Rows.AutoFit: Er
    ws.Range("H1").Font.Size = 24: P ws.Rows(1).RowHeight: Er: ws.Rows(1).RowHeight = 10: ws.Rows(1).AutoFit: P ws.Rows(1).RowHeight: Er
    Sizes = Done()
End Function

Public Function Styles_() As String
    Dim ws As Worksheet, r As Range, s As Style, v As Variant, wb As Workbook
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("B2"): Set wb = ThisWorkbook
    P TypeName(r.Style): Er: P r.Style: Er: P r.Style.Name: Er: P r.Style.NameLocal: Er: P r.Style.BuiltIn: Er: P r.Style.Value: Er: P r.Style.NumberFormat: Er: P r.Style.Font.Name: Er: P r.Style.IncludeNumber: Er: P r.Style.IncludeFont: Er: P r.Style.IncludeAlignment: Er: P r.Style.IncludeBorder: Er: P r.Style.IncludePatterns: Er: P r.Style.IncludeProtection: Er
    r.Style = "Gut": P r.Style.Name: Er: P r.Style.NameLocal: Er: P r.Font.Color: Er: P r.Interior.Color: Er: P r.Style.IncludeNumber: Er: P r.Style.IncludePatterns: Er
    r.Style = "Gut": P r.Style.Name: Er
    r.Style = "Schlecht": P r.Style.Name: Er
    r.Style = "Percent": P r.Style.Name: Er: P r.NumberFormat: Er: P r.Font.Color: Er: P r.Interior.ColorIndex: Er
    r.Style = "Comma": P r.NumberFormat: Er: r.Style = "Currency": P r.NumberFormat: Er: r.Style = "Comma [0]": P r.NumberFormat: Er
    r.Style = "Nothing such": P r.Style.Name: Er
    r.Style = "Normal": P r.Style.Name: Er: P r.NumberFormat: Er
    P ws.Range("B2:C3").Style.Name: Er: ws.Range("C3").Style = "Schlecht": P TypeName(ws.Range("B2:C3").Style): Er: P ws.Range("B2:C3").Style: Er
    P wb.Styles.Count: Er: P wb.Styles("Normal").Name: Er: P wb.Styles("Standard").Name: Er: P wb.Styles(1).Name: Er: P wb.Styles("x").Name: Er: P wb.Styles(0).Name: Er
    Set s = wb.Styles.Add("Mine"): P s.Name: Er: P s.BuiltIn: Er: P s.IncludeNumber: Er: P s.NumberFormat: Er: P wb.Styles.Count: Er
    s.NumberFormat = "0.000": s.Font.Bold = True: s.Interior.Color = vbYellow: s.HorizontalAlignment = xlCenter: s.IncludeProtection = False
    r.Style = "Mine": P r.NumberFormat: Er: P r.Font.Bold: Er: P r.Interior.Color: Er: P r.HorizontalAlignment: Er
    s.Font.Bold = False: P r.Font.Bold: Er: s.NumberFormat = "0.0": P r.NumberFormat: Er
    r.Font.Italic = True: r.Style = "Mine": P r.Font.Italic: Er
    s.Borders(xlBottom).LineStyle = xlContinuous: P r.Borders(xlEdgeBottom).LineStyle: Er
    P wb.Styles.Add("Mine").Name: Er: r.Font.Size = 33: P wb.Styles.Add("From cell", r).Font.Size: Er
    Set r.Style = wb.Styles("From cell"): P r.Style.Name: Er: r.Style = wb.Styles("Mine"): P r.Style.Name: Er: r.Style = wb.Styles("Mine").Name: P r.Style.Name: Er
    P s.Delete: Er: P r.Style.Name: Er: P r.Font.Bold: Er: P r.NumberFormat: Er
    wb.Styles("From cell").Delete: P wb.Styles("Normal").Delete: Er: P wb.Styles.Count: Er
    wb.Styles("Normal").Font.Size = 14: P r.Font.Size: Er: P ws.Range("Z9").Font.Size: Er: P ws.Range("Z9").RowHeight: Er: P ws.StandardHeight: Er: wb.Styles("Normal").Font.Size = 11: P ws.Range("Z9").Font.Size: Er
    Styles_ = Done()
End Function

Public Function Shown() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("B2:B4")
    ws.Range("B2").Value = 1: ws.Range("B3").Value = 5: ws.Range("B4").Value = 9
    r.FormatConditions.Add(xlCellValue, xlGreater, "=4").Interior.Color = vbYellow
    r.FormatConditions(1).Font.Bold = True
    P ws.Range("B2").DisplayFormat.Interior.Color: Er: P ws.Range("B3").DisplayFormat.Interior.Color: Er: P ws.Range("B3").Interior.Color: Er: P ws.Range("B3").DisplayFormat.Font.Bold: Er: P r.DisplayFormat.Interior.Color: Er: P r.DisplayFormat.Font.Bold: Er
    P ws.Range("B3").DisplayFormat.NumberFormat: Er: P ws.Range("B3").DisplayFormat.HorizontalAlignment: Er: P TypeName(ws.Range("B3").DisplayFormat): Er: P ws.Range("B3").DisplayFormat.Borders(xlEdgeTop).LineStyle: Er: P ws.Range("B3").DisplayFormat.Style.Name: Er
    ws.Range("B3").DisplayFormat.Interior.Color = 5: Note
    Shown = Done()
End Function

Public Function Parts_Of_Text() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("A1"): r.Value = "Hello wide world"
    P r.Characters.Count: Er: P r.Characters.Text: Er: P r.Characters(1, 5).Text: Er: P r.Characters(7).Text: Er: P r.Characters(7, 100).Text: Er: P r.Characters(100, 1).Text: Er: P r.Characters(0, 3).Text: Er: P r.Characters(, 5).Text: Er: P r.Characters(Start:=7, Length:=4).Count: Er
    r.Characters(1, 5).Font.Bold = True: P r.Font.Bold: Er: P r.Characters(1, 5).Font.Bold: Er: P r.Characters(1, 7).Font.Bold: Er: P r.Characters(7, 4).Font.Bold: Er: P r.Font.Size: Er
    r.Characters(7, 4).Font.Color = vbRed: P r.Characters(8, 1).Font.Color: Er: P r.Font.Color: Er: P r.Characters(1, 1).Font.Name: Er
    r.Characters(7, 5).Delete: P r.Value: Er: r.Characters(6, 1).Insert "-": P r.Value: Er: r.Characters(1, 5).Text = "Howdy": P r.Value: Er: P r.Characters(1, 5).Font.Bold: Er: r.Characters(1, 5).Caption = "Hi": P r.Value: Er: P r.Characters(1, 2).Font.Bold: Er
    r.Characters.Text = "All new": P r.Value: Er: P r.Font.Bold: Er
    r.Value = 12345: P r.Characters.Text: Er: P r.Characters(1, 2).Text: Er: r.Characters(1, 2).Font.Bold = True: Note: P r.Font.Bold: Er: r.Characters(1, 2).Text = "9": Note: P r.Value: Er
    r.Formula = "=""abc""": P r.Characters.Text: Er: r.Characters(1, 1).Font.Bold = True: Note: P r.Font.Bold: Er
    ws.Range("B1:B2").Value = "xyz": P ws.Range("B1:B2").Characters.Text: Er: P ws.Range("B1:B2").Characters(1, 1).Text: Er: ws.Range("B1:B2").Characters(1, 1).Font.Bold = True: Note: P ws.Range("B2").Font.Bold: Er: P ws.Range("B1").Font.Bold: Er
    P ws.Range("Z1").Characters.Count: Er: P TypeName(r.Characters): Er: P TypeName(r.Characters.Parent): Er
    ws.Range("C1").Value = "a" & vbLf & "b": P ws.Range("C1").Characters.Count: Er: P ws.Range("C1").Characters(2, 1).Text: Er
    Parts_Of_Text = Done()
End Function
