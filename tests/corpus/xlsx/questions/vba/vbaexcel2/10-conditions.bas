' Conditional formats: every kind of rule, their properties, their order, what one sees of them.
'== Questions
Option Explicit

Private Sub Numbers(ws As Worksheet, address As String)
    Dim c As Range, n As Long
    For Each c In ws.Range(address).Cells
        n = n + 1: c.Value = n
    Next
End Sub

' The fill one sees of each cell of a range.
Private Function Seen(r As Range) As String
    Dim c As Range
    For Each c In r.Cells
        Seen = Seen & IIf(Len(Seen) > 0, " ", "") & Hex$(c.DisplayFormat.Interior.Color)
    Next
End Function

Public Function ByValue() As String
    Dim ws As Worksheet, f As Object, i As Long
    On Error Resume Next
    Set ws = Fresh
    Numbers ws, "A1:A6"
    P ws.Range("A1").FormatConditions.Count: Er: P TypeName(ws.Range("A1").FormatConditions): Er: P ws.Range("A1").FormatConditions(1): Er
    For i = 1 To 8
        ws.Range("A1:A6").FormatConditions.Delete
        Set f = ws.Range("A1:A6").FormatConditions.Add(xlCellValue, i, "=2", "=4"): Note
        f.Interior.Color = RGB(255, 0, 0): Note
        P Seen(ws.Range("A1:A6")): Er: P f.Type: Er: P f.Operator: Er: P f.Formula1: Er: P f.Formula2: Er
    Next
    ws.Range("A1:A6").FormatConditions.Delete
    Set f = ws.Range("A1:A6").FormatConditions.Add(xlCellValue, xlGreater, "3"): Note: P f.Formula1: Er
    Set f = ws.Range("A1:A6").FormatConditions.Add(xlCellValue, xlGreater, 3): Note: P f.Formula1: Er
    Set f = ws.Range("A1:A6").FormatConditions.Add(xlCellValue, xlEqual, "text"): Note: P f.Formula1: Er
    Set f = ws.Range("A1:A6").FormatConditions.Add(xlCellValue, xlEqual, "=""text"""): Note: P f.Formula1: Er
    Set f = ws.Range("A1:A6").FormatConditions.Add(xlCellValue, xlLess, "=1.5"): Note: P f.Formula1: Er
    Set f = ws.Range("A1:A6").FormatConditions.Add(xlCellValue, xlLess, 2.5): Note: P f.Formula1: Er
    Set f = ws.Range("A1:A6").FormatConditions.Add(xlCellValue, xlGreater, "=AVERAGE($A$1:$A$6)"): Note: P f.Formula1: Er
    Set f = ws.Range("A1:A6").FormatConditions.Add(xlCellValue, xlGreater, "=MITTELWERT($A$1:$A$6)"): Note: P f.Formula1: Er
    P ws.Range("A1:A6").FormatConditions.Count: Er
    P ws.Range("A1:A6").FormatConditions.Add(xlCellValue, 12, "=1"): Er
    P ws.Range("A1:A6").FormatConditions.Add(xlCellValue, xlBetween, "=1"): Er
    P ws.Range("A1:A6").FormatConditions.Add(xlCellValue): Er
    P ws.Range("A1:A6").FormatConditions.Add(xlCellValue, xlEqual, "=1+"): Er
    P ws.Range("A1:A6").FormatConditions.Count: Er
    ByValue = Done()
End Function

Public Function ByFormula() As String
    Dim ws As Worksheet, f As Object
    On Error Resume Next
    Set ws = Fresh
    Numbers ws, "A1:C4"
    ws.Range("A1").Select
    Set f = ws.Range("A1:C4").FormatConditions.Add(Type:=xlExpression, Formula1:="=$A1>4"): Note
    f.Interior.Color = vbYellow: P Seen(ws.Range("A1:C4")): Er: P f.Formula1: Er: P f.Type: Er: P f.Operator: Er: P f.Formula2: Er
    P f.AppliesTo.Address: Er: P f.Priority: Er: P f.StopIfTrue: Er: P f.PTCondition: Er: P TypeName(f): Er: P f.ScopeType: Er: P f.Text: Er: P f.TextOperator: Er: P f.DateOperator: Er: P f.NumberFormat: Er
    ws.Cells.FormatConditions.Delete: P ws.Cells.FormatConditions.Count: Er
    ' Relative cells of the formula are meant from the active cell.
    ws.Range("B2").Select
    Set f = ws.Range("A1:C4").FormatConditions.Add(xlExpression, , "=A1>5"): f.Interior.Color = vbYellow: P Seen(ws.Range("A1:C4")): Er: P f.Formula1: Er
    ws.Range("A1").Select: P f.Formula1: Er
    ws.Range("A1:C4").FormatConditions.Delete
    ws.Range("A1:C4").Select
    Selection.FormatConditions.Add Type:=xlExpression, Formula1:="=A1=5"
    Selection.FormatConditions(Selection.FormatConditions.Count).SetFirstPriority
    With Selection.FormatConditions(1).Font
        .Color = -16383844
        .TintAndShade = 0
    End With
    With Selection.FormatConditions(1).Interior
        .PatternColorIndex = xlAutomatic
        .Color = 13551615
        .TintAndShade = 0
    End With
    Selection.FormatConditions(1).StopIfTrue = False
    Note
    P Seen(ws.Range("A1:C4")): Er: P ws.Range("B2").DisplayFormat.Font.Color: Er: P ws.Range("A1").FormatConditions(1).Font.Color: Er: P ws.Range("A1").FormatConditions(1).Interior.Color: Er
    P ws.Range("A1:C4").FormatConditions.Add(xlExpression, , "=SUMME(1;2)"): Er
    P ws.Range("A1:C4").FormatConditions.Add(xlExpression): Er
    ByFormula = Done()
End Function

Public Function Order() As String
    Dim ws As Worksheet, a As Object, b As Object, c As Object
    On Error Resume Next
    Set ws = Fresh
    Numbers ws, "A1:A6"
    Set a = ws.Range("A1:A6").FormatConditions.Add(xlCellValue, xlGreater, "=2"): a.Interior.Color = 1
    Set b = ws.Range("A1:A6").FormatConditions.Add(xlCellValue, xlGreater, "=4"): b.Interior.Color = 2
    Set c = ws.Range("A3:B4").FormatConditions.Add(xlCellValue, xlGreater, "=3"): c.Interior.Color = 3
    P Seen(ws.Range("A1:A6")): Er: P a.Priority & b.Priority & c.Priority: Er
    P ws.Range("A1:A6").FormatConditions.Count: Er: P ws.Range("A1").FormatConditions.Count: Er: P ws.Range("A3").FormatConditions.Count: Er: P ws.Range("B3").FormatConditions.Count: Er: P ws.Cells.FormatConditions.Count: Er: P ws.Range("C1").FormatConditions.Count: Er
    c.SetFirstPriority: Note: P Seen(ws.Range("A1:A6")): Er: P a.Priority & b.Priority & c.Priority: Er
    b.SetFirstPriority: Note: P Seen(ws.Range("A1:A6")): Er: P a.Priority & b.Priority & c.Priority: Er
    b.SetLastPriority: Note: P a.Priority & b.Priority & c.Priority: Er
    a.Priority = 3: Note: P a.Priority & b.Priority & c.Priority: Er
    a.Priority = 1: Note: P a.Priority & b.Priority & c.Priority: Er
    a.Priority = 0: Note: a.Priority = 9: Note: P a.Priority & b.Priority & c.Priority: Er
    P ws.Range("A1:A6").FormatConditions(1).Formula1: Er: P ws.Range("A1:A6").FormatConditions(2).Formula1: Er: P ws.Range("A1:A6").FormatConditions(3).Formula1: Er
    ' From here on each rule is fetched anew: objects taken before a change of the ranges mean other rules in Excel.
    ws.Range("A1").FormatConditions(2).ModifyAppliesToRange ws.Range("A1:B2"): Note: P ws.Range("B1").FormatConditions.Count: Er: P ws.Range("B1").FormatConditions(1).AppliesTo.Address: Er: P ws.Range("A5").FormatConditions.Count: Er
    ws.Range("B1").FormatConditions(1).Modify xlCellValue, xlLess, "=5": Note: P ws.Range("B1").FormatConditions(1).Formula1: Er: P ws.Range("B1").FormatConditions(1).Operator: Er: P ws.Range("B1").FormatConditions(1).Interior.Color: Er: P Seen(ws.Range("A1:B6")): Er
    ws.Range("B1").FormatConditions(1).Delete: Note: P ws.Cells.FormatConditions.Count: Er
    ws.Range("A1").FormatConditions.Delete: Note: P ws.Cells.FormatConditions.Count: Er: P ws.Cells.FormatConditions(1).AppliesTo.Address: Er
    ws.Range("A3").FormatConditions.Delete: P ws.Range("B3").FormatConditions(1).AppliesTo.Address: Er
    ws.Range("A3:B4").Copy ws.Range("D1"): P ws.Cells.FormatConditions.Count: Er: P ws.Range("D2").FormatConditions(1).AppliesTo.Address: Er
    ws.Rows(3).Insert: P ws.Range("A5").FormatConditions(1).AppliesTo.Address: Er
    ws.Range("A1:H9").ClearFormats: P ws.Cells.FormatConditions.Count: Er
    Order = Done()
End Function

Public Function Texts() As String
    Dim ws As Worksheet, f As Object, i As Long
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:A6").Value = Application.Transpose(Array("alpha", "beta", "", "gamma", "Alps", 5)): ws.Range("A3").ClearContents
    For i = 0 To 3
        ws.Range("A1:A6").FormatConditions.Delete
        Set f = ws.Range("A1:A6").FormatConditions.Add(Type:=xlTextString, String:="al", TextOperator:=i): Note: f.Interior.Color = vbYellow
        P Seen(ws.Range("A1:A6")): Er: P f.Text: Er: P f.TextOperator: Er: P f.Formula1: Er: P f.Type: Er
    Next
    ws.Range("A1:A6").FormatConditions.Delete
    Set f = ws.Range("A1:A6").FormatConditions.Add(xlBlanksCondition): f.Interior.Color = vbYellow: P Seen(ws.Range("A1:A6")): Er: P f.Formula1: Er
    ws.Range("A1:A6").FormatConditions.Delete
    Set f = ws.Range("A1:A6").FormatConditions.Add(xlNoBlanksCondition): f.Interior.Color = vbYellow: P Seen(ws.Range("A1:A6")): Er: P f.Formula1: Er
    ws.Range("A2").Formula = "=1/0": ws.Range("A1:A6").FormatConditions.Delete
    Set f = ws.Range("A1:A6").FormatConditions.Add(xlErrorsCondition): f.Interior.Color = vbYellow: P Seen(ws.Range("A1:A6")): Er: P f.Formula1: Er
    ws.Range("A1:A6").FormatConditions.Delete
    Set f = ws.Range("A1:A6").FormatConditions.Add(xlNoErrorsCondition): f.Interior.Color = vbYellow: P Seen(ws.Range("A1:A6")): Er: P f.Formula1: Er
    For i = 0 To 9
        ws.Range("A1:A6").FormatConditions.Delete
        Set f = Nothing: Set f = ws.Range("A1:A6").FormatConditions.Add(Type:=xlTimePeriod, DateOperator:=i): Note: P f.DateOperator: Er: P f.Formula1: Er
    Next
    Err.Clear
    ws.Range("A1").Value = Date: ws.Range("A2").Value = Date - 1
    ws.Range("A1:A6").FormatConditions.Delete
    Set f = ws.Range("A1:A6").FormatConditions.Add(Type:=xlTimePeriod, DateOperator:=xlYesterday): f.Interior.Color = vbYellow: P Seen(ws.Range("A1:A6")): Er
    Texts = Done()
End Function

Public Function Statistics() As String
    Dim ws As Worksheet, f As Object
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:A8").Value = Application.Transpose(Array(5, 1, 9, 5, 7, 3, 9, 100))
    Set f = ws.Range("A1:A8").FormatConditions.AddTop10: Note: P TypeName(f): Er: P f.TopBottom: Er: P f.Rank: Er: P f.Percent: Er: P f.Type: Er: P f.CalcFor: Er
    f.Rank = 2: f.Interior.Color = vbYellow: P Seen(ws.Range("A1:A8")): Er
    f.TopBottom = xlTop10Bottom: P Seen(ws.Range("A1:A8")): Er
    f.TopBottom = xlTop10Top: f.Percent = True: f.Rank = 50: P Seen(ws.Range("A1:A8")): Er
    f.Rank = 0: Note: f.Rank = 1001: Note: P f.Rank: Er: f.Rank = 101: Note
    ws.Range("A1:A8").FormatConditions.Delete
    Set f = ws.Range("A1:A8").FormatConditions.AddAboveAverage: Note: P TypeName(f): Er: P f.AboveBelow: Er: P f.NumStdDev: Er: P f.Type: Er
    f.Interior.Color = vbYellow: P Seen(ws.Range("A1:A8")): Er
    f.AboveBelow = xlBelowAverage: P Seen(ws.Range("A1:A8")): Er
    f.AboveBelow = xlEqualAboveAverage: P Seen(ws.Range("A1:A8")): Er
    f.AboveBelow = xlAboveStdDev: f.NumStdDev = 1: Note: P Seen(ws.Range("A1:A8")): Er: P f.NumStdDev: Er
    f.NumStdDev = 4: Note
    ws.Range("A1:A8").FormatConditions.Delete
    Set f = ws.Range("A1:A8").FormatConditions.AddUniqueValues: Note: P TypeName(f): Er: P f.DupeUnique: Er: P f.Type: Er
    f.Interior.Color = vbYellow: P Seen(ws.Range("A1:A8")): Er
    f.DupeUnique = xlDuplicate: P Seen(ws.Range("A1:A8")): Er: P f.DupeUnique: Er
    P f.StopIfTrue: Er: f.StopIfTrue = False: P f.StopIfTrue: Er
    f.NumberFormat = "0.00": Note: P f.NumberFormat: Er: P ws.Range("A1").DisplayFormat.NumberFormat: Er: P ws.Range("A1").NumberFormat: Er: P ws.Range("A1").Text: Er
    f.Font.Bold = True: P ws.Range("A1").DisplayFormat.Font.Bold: Er: P ws.Range("A1").Font.Bold: Er: P f.Font.Bold: Er: P f.Font.Italic: Er: P f.Font.Name: Er: P f.Font.Size: Er: P f.Font.Color: Er: P f.Font.Underline: Er: P f.Font.Strikethrough: Er
    f.Borders.LineStyle = xlContinuous: Note: P f.Borders(xlLeft).LineStyle: Er: P f.Borders(xlEdgeLeft).LineStyle: Er: f.Borders(xlTop).LineStyle = xlDash: Note: P f.Borders(xlTop).LineStyle: Er: P f.Borders(xlTop).Color: Er: P f.Borders(xlTop).Weight: Er: P ws.Range("A1").DisplayFormat.Borders(xlEdgeTop).LineStyle: Er
    f.Font.Name = "Arial": Note: f.Font.Size = 20: Note
    Statistics = Done()
End Function

Public Function Scales() As String
    Dim ws As Worksheet, f As Object, i As Long
    On Error Resume Next
    Set ws = Fresh
    Numbers ws, "A1:A5"
    Set f = ws.Range("A1:A5").FormatConditions.AddColorScale(3): Note: P TypeName(f): Er: P f.Type: Er: P f.ColorScaleCriteria.Count: Er: P f.StopIfTrue: Er: P f.Priority: Er
    For i = 1 To 3
        P f.ColorScaleCriteria(i).Type: Er: P f.ColorScaleCriteria(i).Value: Er: P f.ColorScaleCriteria(i).FormatColor.Color: Er: P f.ColorScaleCriteria(i).Index: Er
    Next
    P Seen(ws.Range("A1:A5")): Er
    f.ColorScaleCriteria(1).Type = xlConditionValueNumber: f.ColorScaleCriteria(1).Value = 2: Note: f.ColorScaleCriteria(1).FormatColor.Color = RGB(0, 0, 0): Note: P Seen(ws.Range("A1:A5")): Er
    f.ColorScaleCriteria(2).Type = xlConditionValueFormula: Note: f.ColorScaleCriteria(2).Value = "=$A$4": Note: P f.ColorScaleCriteria(2).Value: Er: P Seen(ws.Range("A1:A5")): Er
    f.ColorScaleCriteria(3).FormatColor.ThemeColor = xlThemeColorAccent1: Note: f.ColorScaleCriteria(3).FormatColor.TintAndShade = 0.5: Note: P f.ColorScaleCriteria(3).FormatColor.Color: Er: P f.ColorScaleCriteria(3).FormatColor.ThemeColor: Er
    f.ColorScaleCriteria(2).Type = xlConditionValuePercentile: f.ColorScaleCriteria(2).Value = 101: Note
    P f.ColorScaleCriteria(4).Type: Er
    ws.Range("A1:A5").FormatConditions.Delete
    Set f = ws.Range("A1:A5").FormatConditions.AddColorScale(ColorScaleType:=2): P f.ColorScaleCriteria.Count: Er: P f.ColorScaleCriteria(1).FormatColor.Color: Er: P f.ColorScaleCriteria(2).FormatColor.Color: Er: P f.ColorScaleCriteria(1).Type: Er: P f.ColorScaleCriteria(2).Type: Er: P Seen(ws.Range("A1:A5")): Er
    P ws.Range("A1:A5").FormatConditions.AddColorScale(4): Er
    Scales = Done()
End Function

Public Function BarsAndIcons() As String
    Dim ws As Worksheet, f As Object, i As Long
    On Error Resume Next
    Set ws = Fresh
    Numbers ws, "A1:A5"
    Set f = ws.Range("A1:A5").FormatConditions.AddDatabar: Note: P TypeName(f): Er: P f.Type: Er: P f.BarColor.Color: Er: P TypeName(f.BarColor): Er: P f.ShowValue: Er: P f.MinPoint.Type: Er: P f.MaxPoint.Type: Er: P f.MinPoint.Value: Er
    P f.Direction: Er: P f.BarFillType: Er: P f.AxisPosition: Er: P f.AxisColor.Color: Er: P f.BarBorder.Type: Er: P f.NegativeBarFormat.ColorType: Er: P f.NegativeBarFormat.Color.Color: Er: P f.NegativeBarFormat.BorderColorType: Er: P f.PercentMin: Er: P f.PercentMax: Er
    f.MinPoint.Modify xlConditionValueNumber, 0: Note: P f.MinPoint.Type: Er: P f.MinPoint.Value: Er
    f.MaxPoint.Modify NewType:=xlConditionValueFormula, NewValue:="=$A$5*2": Note: P f.MaxPoint.Type: Er: P f.MaxPoint.Value: Er
    f.BarColor.Color = RGB(0, 128, 0): Note: P f.BarColor.Color: Er: f.ShowValue = False: P f.ShowValue: Er: f.BarFillType = xlDataBarFillSolid: P f.BarFillType: Er: f.Direction = xlRTL: P f.Direction: Er
    f.BarBorder.Type = xlDataBarBorderSolid: Note: P f.BarBorder.Type: Er: f.BarBorder.Color.Color = vbRed: Note: P f.BarBorder.Color.Color: Er: f.AxisPosition = xlDataBarAxisMidpoint: Note: P f.AxisPosition: Er
    ws.Range("A1:A5").FormatConditions.Delete
    Set f = ws.Range("A1:A5").FormatConditions.AddIconSetCondition: Note: P TypeName(f): Er: P f.Type: Er: P f.IconSet.ID: Er: P TypeName(f.IconSet): Er: P f.IconSet.Count: Er: P f.IconCriteria.Count: Er: P f.ReverseOrder: Er: P f.ShowIconOnly: Er: P f.PercentileValues: Er
    For i = 1 To 3
        P f.IconCriteria(i).Type: Er: P f.IconCriteria(i).Value: Er: P f.IconCriteria(i).Operator: Er: P f.IconCriteria(i).Icon: Er: P f.IconCriteria(i).Index: Er
    Next
    f.IconSet = ActiveWorkbook.IconSets(xl5Arrows): Note: P f.IconCriteria.Count: Er: P f.IconSet.ID: Er: P f.IconCriteria(5).Value: Er: P f.IconCriteria(2).Value: Er
    With f.IconCriteria(2)
        .Type = xlConditionValueNumber
        .Value = 2
        .Operator = 7
    End With
    Note: P f.IconCriteria(2).Type: Er: P f.IconCriteria(2).Value: Er: P f.IconCriteria(2).Operator: Er
    f.IconCriteria(1).Type = xlConditionValueNumber: Note
    f.ReverseOrder = True: Note: P f.ReverseOrder: Er: P f.IconCriteria(1).Icon: Er: f.ShowIconOnly = True: Note: P f.ShowIconOnly: Er
    P ActiveWorkbook.IconSets.Count: Er: P ActiveWorkbook.IconSets(1).ID: Er: P ActiveWorkbook.IconSets(1).Count: Er: P ActiveWorkbook.IconSets(1).Item(1).Index: Er: P ActiveWorkbook.IconSets(xl3TrafficLights1).ID: Er
    f.IconCriteria(3).Icon = xlIconGreenCheck: Note: P f.IconCriteria(3).Icon: Er: P f.IconSet: Er
    f.IconCriteria(3).Icon = xlIconNoCellIcon: Note: P f.IconCriteria(3).Icon: Er
    BarsAndIcons = Done()
End Function
