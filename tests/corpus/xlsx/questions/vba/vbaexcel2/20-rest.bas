' What is left to know of ranges: edges with different lines, steps from merged cells, names made of cells, arrows, and collections that lose members while they are gone through.
'== Questions
Option Explicit

Private Function Line(b As Border) As String
    Line = Show(b.LineStyle) & "/" & Show(b.Weight) & "/" & Show(b.ColorIndex) & "/" & Show(b.Color)
End Function

Public Function Lines_That_Differ() As String
    Dim ws As Worksheet, r As Range, i As Variant, j As Variant
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("B2:C3")
    ws.Range("B2").Borders(xlEdgeTop).LineStyle = xlContinuous: P Line(r.Borders(xlEdgeTop)): Er
    P r.Borders(xlEdgeTop).LineStyle: Er: P r.Borders(xlEdgeTop).Weight: Er: P r.Borders(xlEdgeTop).Color: Er: P r.Borders(xlEdgeTop).ColorIndex: Er: P r.Borders(xlEdgeTop).ThemeColor: Er: P r.Borders(xlEdgeTop).TintAndShade: Er
    ws.Range("C2").Borders(xlEdgeTop).LineStyle = xlDash: P Line(r.Borders(xlEdgeTop)): Er
    ws.Range("C2").Borders(xlEdgeTop).LineStyle = xlContinuous: ws.Range("C2").Borders(xlEdgeTop).Weight = xlThick: P Line(r.Borders(xlEdgeTop)): Er
    ws.Range("C2").Borders(xlEdgeTop).Weight = xlThin: ws.Range("C2").Borders(xlEdgeTop).Color = vbRed: P Line(r.Borders(xlEdgeTop)): Er
    ws.Range("B2").Borders(xlEdgeTop).LineStyle = xlNone: P Line(r.Borders(xlEdgeTop)): Er
    ws.Cells.Clear
    P r.Borders(xlEdgeTop).ThemeColor: Er: P r.Borders(xlEdgeTop).TintAndShade: Er
    r.Borders(xlEdgeTop).LineStyle = xlContinuous: P r.Borders(xlEdgeTop).ThemeColor: Er: P r.Borders(xlEdgeTop).TintAndShade: Er
    r.Borders(xlEdgeTop).Color = vbRed: P r.Borders(xlEdgeTop).ThemeColor: Er: r.Borders(xlEdgeTop).TintAndShade = 0.5: P r.Borders(xlEdgeTop).Color: Er
    ws.Cells.Clear: r.Borders(xlEdgeLeft).ColorIndex = 3: P Line(r.Borders(xlEdgeLeft)): Er
    ws.Cells.Clear: r.Borders(xlEdgeLeft).ThemeColor = 5: P Line(r.Borders(xlEdgeLeft)): Er
    ws.Cells.Clear: r.Borders(xlEdgeLeft).TintAndShade = 0.5: P Line(r.Borders(xlEdgeLeft)): Er
    ws.Cells.Clear: r.Borders(xlEdgeLeft).ColorIndex = xlNone: P Line(r.Borders(xlEdgeLeft)): Er
    r.Borders(xlEdgeLeft).LineStyle = 1: r.Borders(xlEdgeLeft).ColorIndex = xlNone: Note: P Line(r.Borders(xlEdgeLeft)): Er
    r.Borders(xlEdgeLeft).ColorIndex = 99: Note
    ws.Cells.Clear: r.Borders.ThemeColor = 6: P r.Borders.ThemeColor: Er: r.Borders.TintAndShade = 0.5: P r.Borders.TintAndShade: Er: P r.Borders.Color: Er
    ' One kind of line after another, and one weight after another.
    For Each i In Array(xlThin, xlMedium, xlThick, xlHairline)
        For Each j In Array(xlContinuous, xlDash, xlDashDot, xlDashDotDot, xlDot, xlDouble, xlSlantDashDot)
            r.Borders(xlEdgeLeft).LineStyle = xlNone: r.Borders(xlEdgeLeft).Weight = i: r.Borders(xlEdgeLeft).LineStyle = j: Note
            P i & " then " & j & ": " & r.Borders(xlEdgeLeft).LineStyle & " " & r.Borders(xlEdgeLeft).Weight: Er
        Next
    Next
    For Each j In Array(xlContinuous, xlDash, xlDashDot, xlDashDotDot, xlDot, xlDouble, xlSlantDashDot)
        For Each i In Array(xlThick, xlThin)
            r.Borders(xlEdgeLeft).LineStyle = xlNone: r.Borders(xlEdgeLeft).LineStyle = j: r.Borders(xlEdgeLeft).Weight = i: Note
            P j & " then " & i & ": " & r.Borders(xlEdgeLeft).LineStyle & " " & r.Borders(xlEdgeLeft).Weight: Er
        Next
    Next
    r.Borders(xlEdgeLeft).Weight = 3: Note: P r.Borders(xlEdgeLeft).Weight: Er
    ' Whole columns, whole rows, all cells, several areas.
    ws.Cells.Clear: ws.Columns("C").Borders(xlEdgeLeft).LineStyle = 1: P Line(ws.Range("C500").Borders(xlEdgeLeft)): Er: P Line(ws.Range("B500").Borders(xlEdgeRight)): Er: P Line(ws.Range("C500").Borders(xlEdgeTop)): Er
    ws.Columns("C").Borders(xlEdgeTop).LineStyle = 1: P Line(ws.Range("C1").Borders(xlEdgeTop)): Er: P Line(ws.Range("C2").Borders(xlEdgeTop)): Er: P Line(ws.Columns("C").Borders(xlEdgeTop)): Er
    ws.Cells.Clear: ws.Cells.Borders.LineStyle = 1: P Line(ws.Range("C7").Borders(xlEdgeTop)): Er: P ws.Cells.Borders.LineStyle: Er: P Line(ws.Range("C7:D9").Borders(xlInsideVertical)): Er
    ws.Cells.Clear: ws.Range("A1:B2,D4").Borders.LineStyle = 1: P ws.Range("D4").Borders.LineStyle: Er: P ws.Range("A1:B2").Borders(xlInsideVertical).LineStyle: Er: P ws.Range("A1:B2,D4").Borders.LineStyle: Er: P ws.Range("A1:B2,D5").Borders.LineStyle: Er
    ws.Cells.Clear: P ws.Range("A1,C3").BorderAround(xlContinuous): Er: P ws.Range("A1").Borders.LineStyle: Er: P ws.Range("C3").Borders.LineStyle: Er
    ws.Range("A1").Borders(xlEdgeBottom).LineStyle = 1: P ws.Range("A1").Borders.LineStyle: Er: P ws.Range("A1").Borders.Weight: Er: P ws.Range("A1").Borders.Color: Er
    Lines_That_Differ = Done()
End Function

Public Function Looks_That_Differ() As String
    Dim ws As Worksheet, r As Range
    On Error Resume Next
    Set ws = Fresh: Set r = ws.Range("B2:C3")
    ws.Range("B2").Interior.Color = vbRed: P r.Interior.Color: Er: P r.Interior.ColorIndex: Er: P r.Interior.PatternColor: Er: P r.Interior.PatternColorIndex: Er: P r.Interior.ThemeColor: Er: P r.Interior.TintAndShade: Er: P r.Interior.PatternThemeColor: Er: P r.Interior.PatternTintAndShade: Er: P r.Interior.Pattern: Er
    ws.Range("C2").Interior.ThemeColor = 5: ws.Range("B2").Interior.ThemeColor = 6: P ws.Range("B2:C2").Interior.ThemeColor: Er: P ws.Range("B2:C2").Interior.TintAndShade: Er: P ws.Range("B2:C2").Interior.Color: Er
    r.Interior.TintAndShade = 0.5: P ws.Range("B2").Interior.ThemeColor: Er: P ws.Range("B2").Interior.TintAndShade: Er: P ws.Range("B3").Interior.Pattern: Er: P ws.Range("B3").Interior.ColorIndex: Er
    r.Interior.Pattern = xlGray16: P ws.Range("B2").Interior.ThemeColor: Er: P ws.Range("C2").Interior.ThemeColor: Er: P r.Interior.Pattern: Er: P r.Interior.ThemeColor: Er
    r.Interior.PatternThemeColor = 7: P r.Interior.PatternThemeColor: Er: r.Interior.PatternTintAndShade = -0.5: P r.Interior.PatternTintAndShade: Er: P r.Interior.PatternColor: Er: P r.Interior.PatternColorIndex: Er
    r.Interior.PatternColorIndex = xlNone: Note: P r.Interior.PatternColorIndex: Er: r.Interior.PatternColorIndex = 77: Note
    r.Interior.TintAndShade = 7: Note: r.Interior.ThemeColor = 77: Note: r.Interior.Color = "x": Note: r.Interior.ColorIndex = "x": Note: r.Interior.Pattern = "x": Note
    ws.Cells.Clear: r.Interior.PatternColor = vbRed: P r.Interior.Pattern: Er: P r.Interior.Color: Er: P r.Interior.PatternColor: Er: P r.Interior.ColorIndex: Er
    ws.Cells.Clear: ws.Range("B2").Interior.Pattern = xlPatternLinearGradient: P TypeName(r.Interior.Gradient): Er: P r.Interior.Pattern: Er: P r.Interior.Gradient.Degree: Er
    r.Interior.Pattern = xlPatternLinearGradient: r.Interior.Gradient.ColorStops(1).ThemeColor = 5: P r.Interior.Gradient.ColorStops(1).Color: Er: P r.Interior.Gradient.ColorStops(1).ThemeColor: Er: r.Interior.Gradient.ColorStops(1).TintAndShade = 0.5: P r.Interior.Gradient.ColorStops(1).TintAndShade: Er
    r.Interior.Gradient.ColorStops(1).Position = 0.25: P r.Interior.Gradient.ColorStops(1).Position: Er: r.Interior.Gradient.ColorStops.Add(0.1).Color = vbRed: P r.Interior.Gradient.ColorStops(1).Position: Er: P r.Interior.Gradient.ColorStops(2).Position: Er: P r.Interior.Gradient.ColorStops(3).Position: Er
    r.Interior.Gradient.ColorStops(2).Delete: P r.Interior.Gradient.ColorStops.Count: Er: r.Interior.Gradient.ColorStops.Add 2: Note: r.Interior.Gradient.Degree = 400: Note: P r.Interior.Gradient.Degree: Er: r.Interior.Gradient.Degree = -90: Note: P r.Interior.Gradient.Degree: Er
    ws.Cells.Clear: P r.Font.ThemeColor: Er: r.Font.ColorIndex = xlAutomatic: P r.Font.ThemeColor: Er: P r.Font.TintAndShade: Er
    ws.Range("B2").Font.ThemeColor = 5: P r.Font.ThemeColor: Er: P r.Font.Color: Er: P r.Font.ColorIndex: Er: P r.Font.TintAndShade: Er
    ws.Range("B2").Font.Strikethrough = True: ws.Range("B2").Font.Superscript = True: P r.Font.Strikethrough: Er: P r.Font.Superscript: Er: P r.Font.Subscript: Er: P r.Font.ThemeFont: Er
    r.HorizontalAlignment = xlCenter: r.IndentLevel = 2: P r.HorizontalAlignment: Er: P r.IndentLevel: Er: r.HorizontalAlignment = xlRight: r.IndentLevel = 2: P r.HorizontalAlignment: Er: r.HorizontalAlignment = xlCenter: P r.IndentLevel: Er
    r.WrapText = "x": Note: r.WrapText = 5: P r.WrapText: Er: r.Locked = Null: Note: P r.Locked: Er: r.ReadingOrder = 7: Note: r.HorizontalAlignment = Null: Note: r.MergeCells = Null: Note
    r.Style = 5: Note: r.Style = "": Note: P r.Style.Name: Er
    ws.Range("A1").Value = "abc": ws.Range("A1").Characters(1, 1).Font.Bold = True: P ws.Range("A1:B1").Font.Bold: Er: P ws.Range("A1").Font.FontStyle: Er: ws.Range("A1").Font.Size = 20: P ws.Range("A1").Characters(1, 1).Font.Size: Er: P ws.Range("A1").Font.Bold: Er: ws.Range("A1").Font.Bold = False: P ws.Range("A1").Characters(1, 1).Font.Bold: Er
    P ws.Range("A1").DisplayFormat.Font.Bold: Er: P ws.Range("A1").DisplayFormat.Characters.Count: Er
    Looks_That_Differ = Done()
End Function

Public Function Steps_And_Places() As String
    Dim ws As Worksheet, r As Range, s As String, i As Long
    On Error Resume Next
    Set ws = Fresh
    ws.Range("B3:C4").Merge
    P At(ws.Range("B3").Offset(2, 0)): Er: P At(ws.Range("B3").Offset(0, 2)): Er: P At(ws.Range("B3").Offset(-1, 0)): Er: P At(ws.Range("B3").Offset(0, -1)): Er: P At(ws.Range("B3").Offset(1, 1)): Er: P At(ws.Range("B3").Offset(2, 2)): Er: P At(ws.Range("B3:C4").Offset(2, 1)): Er
    P At(ws.Range("B1").Offset(3, 0)): Er: P At(ws.Range("B5").Offset(-1, 0)): Er: P At(ws.Range("B5").Offset(-2, 0)): Er: P At(ws.Range("A3").Offset(0, 1)): Er: P At(ws.Range("A3").Offset(0, 2)): Er: P At(ws.Range("C4").Offset(1, 0)): Er: P At(ws.Range("B3:D3").Offset(1, 0)): Er
    ws.Range("B7:B9").Merge: P At(ws.Range("B7").Offset(1, 0)): Er: P At(ws.Range("B7").Offset(2, 0)): Er: P At(ws.Range("B7").Offset(0, 1)): Er
    For i = 1 To 70: s = s & IIf(i > 1, ",", "") & "A" & i: Next
    P Len(s): Er: P ws.Range(s).Areas.Count: Er: P ws.Range(Left$(s, 254)).Areas.Count: Er: P ws.Range(Left$(s, 255) & "A").Areas.Count: Er
    P At(Range(ThisWorkbook.Worksheets("Sheet1").Range("A1"), ThisWorkbook.Worksheets("Sheet1").Range("B2"))): Er: P Range(ThisWorkbook.Worksheets("Sheet1").Range("A1"), ThisWorkbook.Worksheets("Sheet1").Range("B2")).Parent.Name: Er
    ThisWorkbook.Names.Add Name:="Beside", RefersToR1C1:="=Data!RC[1]"
    ws.Range("C5").Select: P At(ws.Range("Beside")): Er: P At(Range("Beside")): Er: ws.Range("E9").Select: P At(ws.Range("Beside")): Er: P At(ThisWorkbook.Names("Beside").RefersToRange): Er
    ThisWorkbook.Names("Beside").Delete
    ws.Range("A1").Select: ws.Range("C3:D4").Activate: Er: P At(Selection): Er: P At(ActiveCell): Er: ws.Range("D4").Activate: P At(Selection): Er: P At(ActiveCell): Er
    ws.Range("A1:B2").Select: ws.Range("B2").Activate: ws.Range("A1:C1").Activate: Er: P At(Selection): Er: P At(ActiveCell): Er
    Steps_And_Places = Done()
End Function

Public Function Gone_Through() As String
    Dim ws As Worksheet, x As Variant, n As Long
    On Error Resume Next
    Set ws = Fresh
    For n = 1 To 4: ws.Cells(n, 1).AddComment "c" & n: ws.Hyperlinks.Add ws.Cells(n, 2), "", "A1": Next
    n = 0: For Each x In ws.Comments: x.Delete: n = n + 1: Next: Note: P n & " " & ws.Comments.Count: Er
    n = 0: For Each x In ws.Hyperlinks: x.Delete: n = n + 1: Next: Note: P n & " " & ws.Hyperlinks.Count: Er
    For n = 1 To 4: ws.Range("D1:D2").Offset(0, 2 * n).Value = 1: ws.ListObjects.Add xlSrcRange, ws.Range("D1:D2").Offset(0, 2 * n), , xlNo: Next
    n = 0: For Each x In ws.ListObjects: x.Delete: n = n + 1: Next: Note: P n & " " & ws.ListObjects.Count: Er
    For n = 1 To 4: ws.Range("A1").FormatConditions.Add xlCellValue, xlEqual, "=" & n: Next
    n = 0: For Each x In ws.Range("A1").FormatConditions: x.Delete: n = n + 1: Next: Note: P n & " " & ws.Range("A1").FormatConditions.Count: Er
    For n = 1 To 4: ws.HPageBreaks.Add ws.Cells(n * 5, 1): Next
    n = 0: For Each x In ws.HPageBreaks: x.Delete: n = n + 1: Next: Note: P n & " " & ws.HPageBreaks.Count: Er
    For n = 1 To 4: ThisWorkbook.Styles.Add "S" & n: Next
    For Each x In ThisWorkbook.Styles
        If Not x.BuiltIn Then x.Delete
    Next
    Note: P ThisWorkbook.Styles.Count: Er
    For n = 1 To 6: ws.Cells(n, 1).Value = n: Next
    n = 0: For Each x In ws.Range("A1:A6"): n = n + 1: If x.Value Mod 2 = 1 Then x.Delete xlUp
    Next: Note: P n & " " & Held(ws.Range("A1:A6")): Er
    For n = 1 To 6: ws.Cells(n, 1).Value = n: Next
    n = 0: For Each x In ws.Range("A1:A6").Rows: n = n + 1: If x.Cells(1).Value Mod 2 = 1 Then x.EntireRow.Delete
    Next: Note: P n & " " & Held(ws.Range("A1:A6")): Er
    Gone_Through = Done()
End Function

Public Function Names_Of_Cells() As String
    Dim ws As Worksheet, r As Range, n As Name
    On Error Resume Next
    Set ws = Fresh
    For Each n In ThisWorkbook.Names: n.Delete: Next: Note
    ws.Range("A1:C3").Value = [{"","North","South 1";"Jan",1,2;"Feb",3,4}]
    P ws.Range("A1:C3").CreateNames(Top:=True, Left:=True): Er
    For Each n In ThisWorkbook.Names: P n.Name & " " & n.RefersTo: Er: Next
    P ws.Range("A1:C3").CreateNames(): Er: P ThisWorkbook.Names.Count: Er
    ws.Range("E1").Formula = "=SUM(B2:B3)": ws.Range("E2").Formula = "=SUM($B$2:$C$2)+$B$2:$B$3": ws.Range("E3").Formula = "=B2*2"
    P ws.Range("E1:E3").ApplyNames(): Er: P ws.Range("E1").Formula: Er: P ws.Range("E2").Formula: Er: P ws.Range("E3").Formula: Er
    P ws.Range("G1").ListNames: Er: P Held(ws.Range("G1:H5")): Er: P ws.Range("G1:H4").HorizontalAlignment: Er
    For Each n In ThisWorkbook.Names: n.Delete: Next: Note
    P ws.Range("J1").ListNames: Er: P Held(ws.Range("J1:K2")): Er
    ' Arrows, header rows, and what else a range answers for features it has not.
    P ws.Range("E1").ShowPrecedents: Er: P At(ws.Range("E1").NavigateArrow(True, 1, 1)): Er: P At(ActiveCell): Er: P ws.Range("E1").ShowPrecedents(True): Er: P ws.Range("B2").ShowDependents: Er: P At(ws.Range("B2").NavigateArrow(False, 1, 1)): Er: P At(ws.Range("Z9").NavigateArrow(True, 1, 1)): Er
    ws.Range("L1").Formula = "=1/0": ws.Range("L2").Formula = "=L1+1": P ws.Range("L2").ShowErrors: Er: P ws.Range("B2").ShowErrors: Er: ws.ClearArrows: Note: P ws.Range("Z9").ShowPrecedents: Er
    P ws.Range("A1").ListHeaderRows: Er: P ws.Range("B2:C3").ListHeaderRows: Er: P ws.Range("Z9").ListHeaderRows: Er
    ws.Range("N1").Value = "The quick brown fox jumps over the lazy dog": ws.Range("N2").Value = "and runs": P ws.Range("N1:O2").Justify: Er: P Held(ws.Range("N1:O6")): Er
    P ws.Range("A1").HasRichDataType: Er: P ws.Range("A1").LinkedDataTypeState: Er: P ws.Range("A1").ID: Er: ws.Range("A1").ID = "x": P ws.Range("A1").ID: Er: P ws.Range("A1").MDX: Er
    P TypeName(ws.Range("A1").CellControl): Er: P ws.Range("A1").CellControl.Type: Er: ws.Range("A9").CellControl.SetCheckbox: Er: P ws.Range("A9").CellControl.Type: Er: P ws.Range("A9").Value: Er: P ws.Range("A9:B9").CellControl.Type: Er: ws.Range("A9").Value = True: P ws.Range("A9").Text: Er
    ws.Range("A9").RemoveControls: Er: P ws.Range("A9").CellControl.Type: Er: P ws.Range("A9").Value: Er
    P TypeName(ws.Range("A1").ServerActions): Er: P ws.Range("A1").ServerActions.Count: Er: P TypeName(ws.Range("A1").XPath): Er: P ws.Range("A1").XPath.Value: Er: P TypeName(ws.Range("A1").XPath.Map): Er: P TypeName(ws.Range("A1").SoundNote): Er: P TypeName(ws.Range("A1").SmartTags): Er
    P ws.Range("A1").LocationInTable: Er: P TypeName(ws.Range("A1").PivotTable): Er: P TypeName(ws.Range("A1").PivotCell): Er: P TypeName(ws.Range("A1").QueryTable): Er: P TypeName(ws.Range("A1").PivotField): Er
    P ws.Range("A1").Phonetics.Count: Er: P TypeName(ws.Range("A1").Phonetic): Er: P ws.Range("A1").Phonetic.Text: Er: P ws.Range("A1").Phonetic.Visible: Er: ws.Range("B1").SetPhonetic: Note: ws.Range("B1").Phonetics.Add 1, 2, "no": Er: P ws.Range("B1").Phonetics.Count: Er: P ws.Range("B1").Phonetics(1).Text: Er
    P ws.Range("A1").FormulaLabel: Er: P ws.Range("B2").ApplyOutlineStyles: Er: ws.Range("B2:B3").AllocateChanges: Er: ws.Range("B2:B3").DiscardChanges: Er: ws.Range("B2").DataTypeToText: Er: ws.Range("B2").Run: Er
    P ws.Range("P1").AutoFormat(xlRangeAutoFormatSimple): Er: ws.Range("P1:R3").Value = 1: P ws.Range("P1:R3").AutoFormat(xlRangeAutoFormatSimple): Er: P ws.Range("P1").Font.Bold: Er: P ws.Range("P1").Borders(xlEdgeTop).LineStyle: Er
    ws.Range("T1:T3").Value = [{"b";"a";"c"}]: P ws.Range("T1:T3").SortSpecial(xlPinYin, ws.Range("T1")): Er: P Held(ws.Range("T1:T3")): Er
    ws.Range("B2").ResetContents: Er: P ws.Range("B2").Value: Er: ws.Range("A1:C3").ResetContents: Er: P Held(ws.Range("A1:C3")): Er
    Names_Of_Cells = Done()
End Function
