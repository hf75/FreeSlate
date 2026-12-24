' Series and what hangs on them: names, values and formulas, points, labels, trend lines, error bars, groups.
Option Explicit

' Quarters by regions in A1:D5 of a new sheet, and a chart of them.
Private Function Made(ws As Worksheet, Optional kind As Long = xlColumnClustered, Optional area As String = "A1:D5") As Chart
    Dim r As Long, c As Long
    Set ws = Fresh
    ws.Range("B1").Value = "North": ws.Range("C1").Value = "South": ws.Range("D1").Value = "West"
    For r = 2 To 5
        ws.Cells(r, 1).Value = "Q" & (r - 1)
        For c = 2 To 4
            ws.Cells(r, c).Value = r * 10 + c * c
        Next
    Next
    Set Made = ws.ChartObjects.Add(10, 10, 360, 240).Chart
    Made.SetSourceData ws.Range(area), xlColumns
    Made.ChartType = kind
End Function

Function EachKind() As String
    Dim ws As Worksheet, c As Chart, k As Variant
    On Error Resume Next
    For Each k In Array(51, 52, 57, 4, 65, 5, 69, -4120, 1, -4169, 74, 72, 75, 15, 87, -4151, 82, -4100, 54, -4102, 83, 92, 68)
        Set c = Nothing
        Set c = Made(ws, CLng(k))
        T "# " & k
        Q c.SeriesCollection(1), "Name", "PlotOrder", "AxisGroup", "ChartType", "Type", "Smooth", "InvertIfNegative", "Explosion", "BarShape", "HasDataLabels", "HasErrorBars", "HasLeaderLines", "Has3DEffect", "Shadow", "IsFiltered", "PlotColorIndex", "BubbleSizes": Er
        Q c.SeriesCollection(1), "MarkerStyle", "MarkerSize", "MarkerBackgroundColor", "MarkerBackgroundColorIndex", "MarkerForegroundColor", "MarkerForegroundColorIndex": Er
        Q c.SeriesCollection(1), "PictureType", "PictureUnit", "PictureUnit2", "ApplyPictToSides", "ApplyPictToFront", "ApplyPictToEnd", "InvertColor", "InvertColorIndex": Er
        Q c.SeriesCollection(1).Interior, "Color", "ColorIndex", "Pattern", "PatternColor", "PatternColorIndex", "InvertIfNegative": Er
        Q c.SeriesCollection(1).Border, "LineStyle", "Weight", "Color", "ColorIndex": Er
        Q c.SeriesCollection(1).Format.Fill, "Visible", "Type", "Transparency": Er
        Q c.SeriesCollection(1).Format.Fill.ForeColor, "RGB", "Type", "ObjectThemeColor", "TintAndShade", "Brightness": Er
        Q c.SeriesCollection(1).Format.Line, "Visible", "Weight", "DashStyle", "Style", "Transparency": Er
        Q c.SeriesCollection(1).Format.Line.ForeColor, "RGB", "ObjectThemeColor": Er
        P c.SeriesCollection(1).Formula: Er
        P c.SeriesCollection.Count: Er
    Next
    EachKind = Done()
End Function

Function Sources() As String
    Dim ws As Worksheet, c As Chart, s As Series
    On Error Resume Next
    Set c = Made(ws)
    Set s = c.SeriesCollection(1)
    Q s, "Formula", "FormulaLocal", "FormulaR1C1", "FormulaR1C1Local", "Name", "Values", "XValues"
    s.Name = "Own": P s.Name: P s.Formula
    s.Name = "=Data!$C$1": P s.Name: P s.Formula
    s.Name = "=Data!R1C4": P s.Name: P s.Formula
    s.Name = "=""Text""": P s.Name: P s.Formula
    s.Name = "": P s.Name: P s.Formula
    s.Name = "=Data!$B$1:$C$1": P s.Name: P s.Formula
    s.Name = ws.Range("D1"): P s.Name: P s.Formula
    s.Name = "=Nowhere!$A$1": P s.Name: P s.Formula
    s.Values = Array(3, 1, 2): P s.Values: P s.Formula
    s.Values = ws.Range("C2:C4"): P s.Values: P s.Formula
    s.Values = "=Data!$D$2:$D$5": P s.Formula
    s.Values = "=Data!R2C2:R4C2": P s.Formula
    s.Values = "={4,5,6.5}": P s.Formula
    s.Values = "Data!$D$2:$D$5": P s.Formula
    s.Values = 7: P s.Formula
    s.Values = "text": P s.Formula
    s.Values = Array("x", 2): P s.Formula: P s.Values
    s.XValues = Array("a", "b"): P s.XValues: P s.Formula
    s.XValues = ws.Range("A3:A5"): P s.XValues: P s.Formula
    s.XValues = "=Data!$A$2:$A$5": P s.Formula
    s.XValues = "one": P s.XValues: P s.Formula
    s.XValues = Array(1, 2.5): P s.XValues: P s.Formula
    s.XValues = "=Data!$A$2:$B$5": P s.XValues: P s.Formula
    s.XValues = "": P s.XValues: P s.Formula
    s.Formula = "=SERIES(Data!$B$1,Data!$A$2:$A$5,Data!$B$2:$B$5,1)": P s.Formula
    s.Formula = "=SERIES(,,Data!$C$2:$C$5,1)": P s.Formula: P s.Name: P s.XValues
    s.Formula = "=SERIES(""T"",{""x"",""y""},{1,2},1)": P s.Formula: P s.Name
    s.Formula = "=SUM(Data!$B$2:$B$5)": P s.Formula
    s.Formula = "=SERIES(Data!$B$1,Data!$A$2:$A$5,Data!$B$2:$B$5,3)": P s.Formula: P s.PlotOrder
    s.FormulaR1C1 = "=SERIES(Data!R1C3,Data!R2C1:R5C1,Data!R2C3:R5C3,1)": P s.Formula: P s.PlotOrder
    P c.SeriesCollection(1).Name
    P c.SeriesCollection(3).Name
    Sources = Done()
End Function

Function OddCells() As String
    Dim ws As Worksheet, c As Chart, s As Series
    On Error Resume Next
    Set c = Made(ws)
    Set s = c.SeriesCollection(1)
    ws.Range("B2").Value = "text": ws.Range("B3").ClearContents: ws.Range("B4").Formula = "=1/0": ws.Range("B5").Formula = "=NA()"
    P s.Values: Er
    ws.Range("B3").Value = True
    P s.Values: Er
    ws.Range("A2").Value = 5: ws.Range("A3").Value = DateSerial(2026, 1, 2): ws.Range("A4").ClearContents
    P s.XValues: Er
    ws.Range("A2").NumberFormat = "0.00"
    P s.XValues: Er
    ws.Range("B2:B5").Value = 3
    ws.Rows(3).Hidden = True
    P s.Values: Er
    P s.XValues: Er
    P s.Points.Count: Er
    c.PlotVisibleOnly = False
    P s.Values: Er
    P s.Points.Count: Er
    ws.Columns(3).Hidden = True
    P c.SeriesCollection.Count
    c.PlotVisibleOnly = True
    P c.SeriesCollection.Count
    P c.FullSeriesCollection.Count
    P c.SeriesCollection(2).Name: Er
    P c.SeriesCollection(2).Values: Er
    c.DisplayBlanksAs = xlZero: P c.DisplayBlanksAs
    c.DisplayBlanksAs = xlInterpolated: P c.DisplayBlanksAs
    c.DisplayBlanksAs = 77: P c.DisplayBlanksAs
    OddCells = Done()
End Function

Function InTheirRow() As String
    Dim ws As Worksheet, c As Chart, s As Series, o As Object
    On Error Resume Next
    Set c = Made(ws)
    Set s = c.SeriesCollection.NewSeries
    Q s, "Name", "PlotOrder", "Formula", "ChartType", "Values", "XValues"
    P c.SeriesCollection.Count
    s.Values = ws.Range("B2:B5")
    Q s, "Name", "Formula", "XValues"
    Set s = Nothing
    Set s = c.SeriesCollection.Add(ws.Range("C1:C5"), xlColumns, True, False)
    P TypeName(s)
    P c.SeriesCollection.Count
    P c.SeriesCollection(5).Formula: Er
    c.SeriesCollection.Add Source:=ws.Range("A1:B5"), Rowcol:=xlColumns, SeriesLabels:=True, CategoryLabels:=True, Replace:=False: Er
    P c.SeriesCollection.Count
    P c.SeriesCollection(6).Formula: Er
    P c.SeriesCollection("South").PlotOrder: Er
    P c.SeriesCollection("Nobody").PlotOrder: Er
    P c.SeriesCollection(0).Name: Er
    P c.SeriesCollection(20).Name: Er
    c.SeriesCollection(6).Delete: Er
    c.SeriesCollection(5).Delete: Er
    c.SeriesCollection(4).Delete: Er
    P c.SeriesCollection.Count
    c.SeriesCollection(3).PlotOrder = 1
    For Each o In c.SeriesCollection
        T o.Name & " " & o.PlotOrder & " " & o.Formula
    Next
    c.SeriesCollection(1).PlotOrder = 9: Er
    P c.SeriesCollection(3).Name
    c.FullSeriesCollection(2).IsFiltered = True: Er
    P c.SeriesCollection.Count
    P c.FullSeriesCollection.Count
    P c.SeriesCollection(2).Name: Er
    P c.FullSeriesCollection(2).Name: Er
    P c.FullSeriesCollection(2).Formula: Er
    c.FullSeriesCollection(2).IsFiltered = False: Er
    P c.SeriesCollection.Count
    P c.ChartGroups(1).CategoryCollection.Count: Er
    P c.ChartGroups(1).FullCategoryCollection(2).Name: Er
    c.ChartGroups(1).FullCategoryCollection(2).IsFiltered = True: Er
    P c.ChartGroups(1).CategoryCollection.Count: Er
    P c.SeriesCollection(1).Values: Er
    P c.SeriesCollection(1).XValues: Er
    P c.SeriesCollection(1).Points.Count: Er
    c.ChartGroups(1).FullCategoryCollection(2).IsFiltered = False: Er
    ws.Range("A6").Value = "Q5": ws.Range("B6").Value = 60: ws.Range("C6").Value = 61: ws.Range("D6").Value = 62
    c.SeriesCollection.Extend ws.Range("A6:D6"): Er
    P c.SeriesCollection(1).Formula
    P c.SeriesCollection(2).Formula
    Do While c.SeriesCollection.Count > 0
        c.SeriesCollection(1).Delete
        If Err.Number <> 0 Then Exit Do
    Loop
    P c.SeriesCollection.Count
    P c.ChartType: Er
    P c.HasTitle: Er
    P c.HasLegend: Er
    P c.HasAxis(xlValue): Er
    InTheirRow = Done()
End Function

Function PointsOf() As String
    Dim ws As Worksheet, c As Chart, s As Series, n As Point, k As Variant
    On Error Resume Next
    For Each k In Array(51, 65, 5, -4169, 15, 1, 54, 87)
        Set c = Nothing
        Set c = Made(ws, CLng(k))
        T "# " & k
        Set s = c.SeriesCollection(1)
        P s.Points.Count
        Set n = Nothing
        Set n = s.Points(2): Er
        Q n, "Name", "HasDataLabel", "Explosion", "InvertIfNegative", "MarkerStyle", "MarkerSize", "MarkerBackgroundColor", "MarkerForegroundColor", "MarkerBackgroundColorIndex", "SecondaryPlot", "Shadow", "Has3DEffect", "PictureType": Er
        Q n.Interior, "Color", "ColorIndex", "Pattern": Er
        Q n.Border, "LineStyle", "Weight", "Color", "ColorIndex": Er
        Q n.Format.Fill.ForeColor, "RGB", "ObjectThemeColor": Er
        n.Interior.Color = RGB(200, 30, 40): Er
        P n.Interior.Color: Er
        P n.Interior.ColorIndex: Er
        P s.Points(1).Interior.Color: Er
        P s.Interior.Color: Er
        n.Explosion = 25: Er
        P n.Explosion: Er
        P s.Explosion: Er
        n.MarkerStyle = xlMarkerStyleDiamond: Er
        P n.MarkerStyle: Er
        P s.MarkerStyle: Er
        n.HasDataLabel = True: Er
        P n.DataLabel.Text: Er
        P s.HasDataLabels: Er
        P s.Points(1).HasDataLabel: Er
        n.DataLabel.Text = "Mine": Er
        P n.DataLabel.Text: Er
        P n.DataLabel.AutoText: Er
        n.DataLabel.AutoText = True: Er
        P n.DataLabel.Text: Er
        n.HasDataLabel = False: Er
        P s.HasDataLabels: Er
        n.Interior.ColorIndex = xlAutomatic: Er
        P n.Interior.Color: Er
        n.Interior.ColorIndex = 5: Er
        P n.Interior.Color: Er
        n.Interior.ColorIndex = xlNone: Er
        P n.Interior.ColorIndex: Er
        P n.Format.Fill.Visible: Er
        n.Format.Fill.ForeColor.RGB = 255: Er
        P n.Interior.Color: Er
    Next
    P s.Points(0).Name: Er
    P s.Points(5).Name: Er
    P s.Points(99).Name: Er
    c.ChartGroups(1).VaryByCategories = False
    PointsOf = Done()
End Function

Private Sub Tell(l As Object)
    Q l, "ShowValue", "ShowCategoryName", "ShowSeriesName", "ShowPercentage", "ShowBubbleSize", "ShowLegendKey", "ShowRange", "Separator", "Position", "Type", "AutoText", "NumberFormat", "NumberFormatLinked", "Orientation", "HorizontalAlignment", "VerticalAlignment", "ReadingOrder", "Shadow"
End Sub

Function Labels() As String
    Dim ws As Worksheet, c As Chart, s As Series, k As Variant, i As Long
    On Error Resume Next
    For Each k In Array(51, 52, 65, 5, -4120, -4169, 15, 1, -4151, 54)
        Set c = Nothing
        Set c = Made(ws, CLng(k))
        T "# " & k
        Set s = c.SeriesCollection(1)
        P s.DataLabels.Count: Er
        s.HasDataLabels = True: Er
        P s.DataLabels.Count: Er
        Tell s.DataLabels: Er
        P s.DataLabels(2).Text: Er
        P s.DataLabels(2).Caption: Er
        P s.Points(3).DataLabel.Text: Er
        s.DataLabels.ShowCategoryName = True: Er
        P s.DataLabels(2).Text: Er
        s.DataLabels.ShowSeriesName = True: Er
        P s.DataLabels(2).Text: Er
        s.DataLabels.Separator = "/": Er
        P s.DataLabels(2).Text: Er
        s.DataLabels.Separator = vbLf: Er
        P s.DataLabels(2).Text: Er
        s.DataLabels.ShowPercentage = True: Er
        P s.DataLabels(2).Text: Er
        s.DataLabels.NumberFormat = "0.0": Er
        P s.DataLabels(2).Text: Er
        P s.DataLabels.NumberFormatLinked: Er
        For i = -4177 To 7
            If i < -4100 Or i >= 0 Then
                Err.Clear
                s.DataLabels.Position = i
                If Err.Number = 0 Then Ps i, s.DataLabels.Position
                Err.Clear
            End If
        Next
        s.DataLabels(2).Delete: Er
        P s.DataLabels.Count: Er
        P s.Points(2).HasDataLabel: Er
        s.DataLabels.Delete: Er
        P s.HasDataLabels: Er
    Next
    Labels = Done()
End Function

Function Applied() As String
    Dim ws As Worksheet, c As Chart, s As Series, k As Variant, i As Variant
    On Error Resume Next
    For Each k In Array(51, 5, 15)
        Set c = Nothing
        Set c = Made(ws, CLng(k))
        T "# " & k
        Set s = c.SeriesCollection(1)
        For Each i In Array(-4142, 2, 3, 4, 5, 6)
            s.ApplyDataLabels i: Er
            P s.HasDataLabels
            Tell s.DataLabels: Er
        Next
        s.ApplyDataLabels Type:=xlDataLabelsShowValue, LegendKey:=True, AutoText:=True, HasLeaderLines:=True, ShowSeriesName:=True, ShowCategoryName:=True, ShowValue:=False, ShowPercentage:=False, ShowBubbleSize:=False, Separator:="; ": Er
        Tell s.DataLabels: Er
        P s.DataLabels(1).Text: Er
        P s.HasLeaderLines: Er
        c.ApplyDataLabels: Er
        P c.SeriesCollection(2).HasDataLabels: Er
        s.Points(2).ApplyDataLabels xlDataLabelsShowLabel: Er
        P s.Points(2).DataLabel.Text: Er
        Q s.DataLabels.Font, "Size", "Name", "Bold", "Italic", "Color", "ColorIndex", "Underline", "Background": Er
        s.DataLabels.Font.Size = 14: Er
        s.DataLabels.Font.Bold = True: Er
        s.DataLabels.Font.Color = vbRed: Er
        Q s.DataLabels(1).Font, "Size", "Bold", "Color": Er
        s.DataLabels.Orientation = 45: Er
        P s.DataLabels.Orientation: Er
        s.DataLabels.Orientation = xlUpward: Er
        P s.DataLabels.Orientation: Er
    Next
    Applied = Done()
End Function

Private Sub TellLine(l As Trendline)
    Q l, "Name", "NameIsAuto", "Type", "Index", "Order", "Period", "Forward", "Backward", "Forward2", "Backward2", "Intercept", "InterceptIsAuto", "DisplayEquation", "DisplayRSquared"
End Sub

Function Trends() As String
    Dim ws As Worksheet, c As Chart, s As Series, k As Variant, i As Variant, l As Trendline
    On Error Resume Next
    For Each k In Array(51, -4169, 65, 5, 1)
        Set c = Nothing
        Set c = Made(ws, CLng(k))
        ws.Range("B2:B5").Value = [{3;7;8.5;15}]
        T "# " & k
        Set s = c.SeriesCollection(1)
        P s.Trendlines.Count: Er
        For Each i In Array(-4132, -4133, 3, 4, 5, 6)
            Set l = Nothing
            Set l = s.Trendlines.Add(i): Er
            TellLine l: Er
            l.DisplayEquation = True: Er
            l.DisplayRSquared = True: Er
        Next
        P s.Trendlines.Count: Er
        P s.Trendlines(2).Name: Er
        P c.Legend.LegendEntries.Count: Er
        s.Trendlines(1).Delete: Er
        P s.Trendlines.Count: Er
        P s.Trendlines(1).Name: Er
        Set l = Nothing
        Set l = s.Trendlines.Add(Type:=xlPolynomial, Order:=3, Forward:=0.5, Backward:=0.5, DisplayEquation:=True, DisplayRSquared:=True, Name:="Mine"): Er
        TellLine l: Er
        l.NameIsAuto = True: Er
        P l.Name: Er
        l.Order = 7: Er
        P l.Order: Er
        l.Type = xlLinear: Er
        l.Intercept = 2: Er
        TellLine l: Er
        l.InterceptIsAuto = True: Er
        P l.Intercept: Er
        l.Forward = 2: Er
        P l.Forward2: Er
        Q l.Border, "LineStyle", "Weight", "Color", "ColorIndex": Er
        Q l.Format.Line, "Visible", "Weight", "DashStyle": Er
    Next
    s.Trendlines.Add xlMovingAvg, Period:=9: Er
    s.Trendlines.Add xlPolynomial, Order:=1: Er
    s.Trendlines.Add 99: Er
    Trends = Done()
End Function

Function Bars() As String
    Dim ws As Worksheet, c As Chart, s As Series, k As Variant, i As Variant
    On Error Resume Next
    For Each k In Array(51, -4169, 65, 5, 1, 15, 54)
        Set c = Nothing
        Set c = Made(ws, CLng(k))
        T "# " & k
        Set s = c.SeriesCollection(1)
        P s.HasErrorBars
        P s.ErrorBars.EndStyle: Er
        s.HasErrorBars = True: Er
        P s.HasErrorBars
        P s.ErrorBars.EndStyle: Er
        Q s.ErrorBars.Border, "LineStyle", "Weight", "Color", "ColorIndex": Er
        Q s.ErrorBars.Format.Line, "Visible", "Weight", "DashStyle": Er
        For Each i In Array(1, 2, 3, -4142)
            s.ErrorBar xlY, i, xlFixedValue, 5: Er
            P s.HasErrorBars
        Next
        s.ErrorBar Direction:=xlY, Include:=xlBoth, Type:=xlPercent, Amount:=10: Er
        P s.HasErrorBars
        s.ErrorBar xlY, xlBoth, xlStDev, 2: Er
        s.ErrorBar xlY, xlBoth, xlStError: Er
        s.ErrorBar xlY, xlBoth, xlCustom, Array(1, 2, 3, 4), "=Data!R2C3:R5C3": Er
        P s.HasErrorBars
        s.ErrorBar xlX, xlBoth, xlFixedValue, 1: Er
        s.ErrorBars.EndStyle = xlNoCap: Er
        P s.ErrorBars.EndStyle: Er
        s.ErrorBars.Delete: Er
        P s.HasErrorBars
        s.ErrorBar 7, xlBoth, xlFixedValue, 1: Er
    Next
    Bars = Done()
End Function

Private Sub Group(g As ChartGroup)
    Q g, "Index", "AxisGroup", "GapWidth", "Overlap", "VaryByCategories", "HasSeriesLines", "HasDropLines", "HasHiLoLines", "HasUpDownBars", "HasRadarAxisLabels", "Has3DShading"
    Q g, "DoughnutHoleSize", "FirstSliceAngle", "BubbleScale", "SizeRepresents", "ShowNegativeBubbles", "SplitType", "SplitValue", "SecondPlotSize"
End Sub

Function Groups() As String
    Dim ws As Worksheet, c As Chart, k As Variant
    On Error Resume Next
    For Each k In Array(51, 52, 53, 58, 65, 63, 5, 68, 71, -4120, 1, 76, -4169, 15, -4151, 82, -4100, 54, 83, 98)
        Set c = Nothing
        Set c = Made(ws, CLng(k))
        T "# " & k
        P c.ChartGroups.Count
        Group c.ChartGroups(1): Er
        With c.ChartGroups(1)
            .GapWidth = 80: Er
            .GapWidth = 501: Er
            .Overlap = -20: Er
            .Overlap = 101: Er
            .VaryByCategories = Not .VaryByCategories: Er
            .HasDropLines = True: Er
            .HasHiLoLines = True: Er
            .HasUpDownBars = True: Er
            .HasSeriesLines = True: Er
            .DoughnutHoleSize = 30: Er
            .DoughnutHoleSize = 5: Er
            .FirstSliceAngle = 90: Er
            .FirstSliceAngle = 361: Er
            .BubbleScale = 50: Er
            .BubbleScale = 301: Er
            .SplitType = xlSplitByValue: Er
            .SplitValue = 30: Er
            .SecondPlotSize = 40: Er
            .SecondPlotSize = 3: Er
        End With
        Group c.ChartGroups(1): Er
        P c.ColumnGroups.Count: Er
        P c.LineGroups.Count: Er
        P c.PieGroups.Count: Er
    Next
    Groups = Done()
End Function

Function Mixed() As String
    Dim ws As Worksheet, c As Chart, k As Variant, i As Long
    On Error Resume Next
    For Each k In Array(4, 65, 1, 57, -4169, 72, 5, -4120, 15, -4151, 52, 54, 83, 88)
        Set c = Nothing
        Set c = Made(ws)
        T "# " & k
        c.SeriesCollection(2).ChartType = k: Er
        Ps c.SeriesCollection(1).ChartType, c.SeriesCollection(2).ChartType, c.SeriesCollection(3).ChartType: Er
        P c.ChartType: Er
        P c.ChartGroups.Count
        c.SeriesCollection(2).AxisGroup = xlSecondary: Er
        Ps c.SeriesCollection(1).AxisGroup, c.SeriesCollection(2).AxisGroup, c.SeriesCollection(3).AxisGroup: Er
        P c.ChartGroups.Count
        Ps c.HasAxis(xlCategory, xlPrimary), c.HasAxis(xlValue, xlPrimary), c.HasAxis(xlCategory, xlSecondary), c.HasAxis(xlValue, xlSecondary): Er
        For i = 1 To c.SeriesCollection.Count
            Ps c.SeriesCollection(i).Name, c.SeriesCollection(i).PlotOrder, c.SeriesCollection(i).Type: Er
        Next
        P c.ColumnGroups.Count: Er
        P c.LineGroups.Count: Er
        c.HasAxis(xlCategory, xlSecondary) = True: Er
        P c.HasAxis(xlCategory, xlSecondary): Er
        c.SeriesCollection(2).AxisGroup = xlPrimary: Er
        P c.ChartGroups.Count
        c.SeriesCollection(1).AxisGroup = xlSecondary: Er
        c.SeriesCollection(3).AxisGroup = xlSecondary: Er
        Ps c.SeriesCollection(1).AxisGroup, c.SeriesCollection(2).AxisGroup, c.SeriesCollection(3).AxisGroup: Er
    Next
    Mixed = Done()
End Function

Function LooksSet() As String
    Dim ws As Worksheet, c As Chart, s As Series
    On Error Resume Next
    Set c = Made(ws, xlLineMarkers)
    Set s = c.SeriesCollection(1)
    s.MarkerStyle = xlMarkerStyleSquare: s.MarkerSize = 12: s.MarkerBackgroundColor = vbYellow: s.MarkerForegroundColor = vbBlue
    Q s, "MarkerStyle", "MarkerSize", "MarkerBackgroundColor", "MarkerForegroundColor", "MarkerBackgroundColorIndex", "MarkerForegroundColorIndex"
    P s.Border.Color
    P s.Format.Line.ForeColor.RGB
    P s.Format.Fill.ForeColor.RGB
    s.MarkerSize = 1: P s.MarkerSize
    s.MarkerSize = 73: P s.MarkerSize
    s.MarkerBackgroundColorIndex = 3: P s.MarkerBackgroundColor
    s.MarkerForegroundColorIndex = xlNone: P s.MarkerForegroundColorIndex: P s.MarkerForegroundColor
    s.MarkerStyle = xlMarkerStyleNone: P s.MarkerStyle: P s.ChartType: P c.ChartType
    s.MarkerStyle = xlMarkerStyleAutomatic: P s.MarkerStyle
    s.MarkerStyle = 5: P s.MarkerStyle
    s.Smooth = True: P s.Smooth
    s.Border.Color = vbGreen: P s.Border.Color: P s.Format.Line.ForeColor.RGB
    s.Border.Weight = xlThick: P s.Border.Weight: P s.Format.Line.Weight
    s.Border.Weight = xlHairline: P s.Border.Weight: P s.Format.Line.Weight
    s.Border.LineStyle = xlDash: P s.Border.LineStyle: P s.Format.Line.DashStyle
    s.Border.LineStyle = xlNone: P s.Border.LineStyle: P s.Format.Line.Visible
    s.Border.LineStyle = xlAutomatic: P s.Border.LineStyle: P s.Border.Color
    s.Format.Line.Visible = msoTrue: s.Format.Line.ForeColor.RGB = RGB(1, 2, 3): s.Format.Line.Weight = 3.5: P s.Border.Color: P s.Border.Weight: P s.Format.Line.Weight
    s.Format.Line.DashStyle = msoLineSysDot: P s.Border.LineStyle
    s.Format.Line.Visible = msoFalse: P s.Border.LineStyle: P s.Border.ColorIndex
    Set c = Made(ws)
    Set s = c.SeriesCollection(1)
    s.Interior.Color = RGB(10, 200, 30): P s.Interior.Color: P s.Interior.ColorIndex: P s.Interior.Pattern: P s.Format.Fill.ForeColor.RGB: P s.Points(1).Interior.Color
    s.Interior.ColorIndex = 6: P s.Interior.Color: P s.Interior.ColorIndex
    s.Interior.ColorIndex = xlNone: P s.Interior.ColorIndex: P s.Format.Fill.Visible
    s.Interior.ColorIndex = xlAutomatic: P s.Interior.ColorIndex: P s.Interior.Color
    s.Interior.Pattern = xlGray50: P s.Interior.Pattern: P s.Format.Fill.Type
    s.Format.Fill.ForeColor.ObjectThemeColor = msoThemeColorAccent3: P s.Interior.Color: P s.Format.Fill.ForeColor.ObjectThemeColor
    s.Format.Fill.ForeColor.TintAndShade = 0.4: P s.Interior.Color: P s.Format.Fill.ForeColor.TintAndShade
    s.Format.Fill.ForeColor.Brightness = -0.25: P s.Interior.Color: P s.Format.Fill.ForeColor.Brightness
    s.Format.Fill.Transparency = 0.5: P s.Format.Fill.Transparency
    s.Format.Fill.Solid: P s.Format.Fill.Type
    s.Format.Fill.TwoColorGradient msoGradientHorizontal, 1: P s.Format.Fill.Type: P s.Format.Fill.GradientStops.Count
    s.Format.Fill.Patterned msoPatternWave: P s.Format.Fill.Type: P s.Format.Fill.Pattern
    s.Format.Fill.Visible = msoFalse: P s.Interior.ColorIndex: P s.Format.Fill.Visible
    s.InvertIfNegative = True: P s.InvertIfNegative: P s.InvertColor: P s.InvertColorIndex
    s.InvertColor = vbRed: P s.InvertColor
    s.ClearFormats: Er
    s.Shadow = True: P s.Shadow: P s.Format.Shadow.Visible
    s.Format.Shadow.Visible = msoFalse: P s.Shadow
    s.Format.Glow.Radius = 4: P s.Format.Glow.Radius
    s.Format.SoftEdge.Radius = 3: P s.Format.SoftEdge.Radius
    s.ApplyPictToSides = True: P s.ApplyPictToSides
    P s.Parent.Count: Er
    P TypeName(s.Parent)
    s.Select: Er
    c.ChartObjects(1).Activate: Er
    LooksSet = Done()
End Function

' What stands at a trend line, after the chart was told to draw itself.
Function Equations() As String
    Dim ws As Worksheet, c As Chart, s As Series, l As Trendline, v As Variant, i As Long, k As Variant
    On Error Resume Next
    Set c = Made(ws, xlXYScatter)
    For i = 1 To 4: ws.Cells(i + 1, 1).Value = i: Next
    Set s = c.SeriesCollection(1)
    Set l = s.Trendlines.Add(xlLinear)
    l.DisplayEquation = True: l.DisplayRSquared = True
    For Each v In Array("3;7;8.5;15", "1000;5000;123456;7", "0.0001;0.0003;0.0002;0.0007", "1e10;3e10;2e10;2.5e10", "-18.571;-40;-55.2;-80", "100000;210000;290000;412345")
        For i = 0 To 3: ws.Cells(i + 2, 2).Value = Val(Split(v, ";")(i)): Next
        c.Refresh: DoEvents
        T v & " > " & l.DataLabel.Text: Er
    Next
    P l.DataLabel.NumberFormat: Er
    P l.DataLabel.AutoText: Er
    l.DataLabel.NumberFormat = "0,00": Er
    P l.DataLabel.NumberFormat: Er
    P l.DataLabel.Text: Er
    l.DataLabel.Text = "Mine": Er
    P l.DataLabel.Text: Er
    P l.DataLabel.AutoText: Er
    l.DataLabel.AutoText = True: Er
    P l.DataLabel.Text: Er
    P TypeName(l.DataLabel.Parent): Er
    l.DataLabel.Delete: Er
    P l.DisplayEquation: P l.DisplayRSquared: Er
    Equations = Done()
End Function

' Patterns in the words of old and of today.
Function Patterned() As String
    Dim ws As Worksheet, c As Chart, s As Series, k As Variant
    On Error Resume Next
    Set c = Made(ws)
    Set s = c.SeriesCollection(1)
    s.Interior.Color = RGB(10, 20, 30)
    s.Interior.Pattern = xlGray25: Er
    Ps s.Interior.Color, s.Interior.PatternColor, s.Format.Fill.ForeColor.RGB, s.Format.Fill.BackColor.RGB: Er
    s.Interior.PatternColor = vbRed: Er
    Ps s.Interior.Color, s.Interior.PatternColor, s.Format.Fill.ForeColor.RGB, s.Format.Fill.BackColor.RGB: Er
    s.Interior.Color = vbBlue: Er
    Ps s.Interior.Color, s.Interior.PatternColor, s.Format.Fill.ForeColor.RGB, s.Format.Fill.BackColor.RGB, s.Interior.Pattern: Er
    For Each k In Array(-4126, -4125, -4124, 17, 18, -4128, -4166, -4121, -4162, 9, 10, 11, 12, 13, 14, 15, 16, 1, -4105, -4142)
        s.Interior.Pattern = k: Er
        Ps k, s.Interior.Pattern, s.Format.Fill.Pattern, s.Format.Fill.Type, s.Format.Fill.Visible, s.Interior.Color: Er
    Next
    Set s = c.SeriesCollection(2)
    For Each k In Array(1, 3, 5, 7, 13, 14, 15, 16, 18, 19, 21, 22, 23, 24, 32, 36, 48)
        s.Format.Fill.Patterned k: Er
        Ps k, s.Interior.Pattern, s.Interior.ColorIndex: Er
    Next
    Patterned = Done()
End Function

' Formats of labels, names that are numbers, sizes out of cells.
Function Formats() As String
    Dim ws As Worksheet, c As Chart, s As Series, k As Variant, i As Long
    On Error Resume Next
    Set c = Made(ws)
    Set s = c.SeriesCollection(1)
    s.HasDataLabels = True
    For Each k In Array("0.00", "0,00", "0,0", "#,##0", "#.##0", "0%", "General", "Standard", "@", "0;;", "[Red]0", "[Rot]0", "x0", "TT.MM.JJJJ", "dd.mm.yyyy")
        s.DataLabels.NumberFormat = k: Er
        Ps k, s.DataLabels.NumberFormat, s.DataLabels.NumberFormatLocal, s.DataLabels(1).Text, s.DataLabels.NumberFormatLinked: Er
    Next
    For i = 1 To 4: ws.Cells(i + 1, 1).Value = i * 1.5: Next
    P s.XValues: Er
    P c.Axes(xlCategory).CategoryNames: Er
    P c.Axes(xlCategory).CategoryType: Er
    ws.Range("A3").Value = "word"
    P s.XValues: Er
    P c.Axes(xlCategory).CategoryNames: Er
    c.ChartType = xlBubble: Er
    P c.SeriesCollection.Count
    Set s = c.SeriesCollection(1)
    P s.BubbleSizes: Er
    s.BubbleSizes = ws.Range("D2:D5"): Er
    P s.BubbleSizes: Er
    P s.Formula: Er
    s.BubbleSizes = "=Data!R2C3:R5C3": Er
    P s.BubbleSizes: Er
    Formats = Done()
End Function

' The patterns of today in the words of old.
Function AllPatterns() As String
    Dim ws As Worksheet, c As Chart, s As Series, i As Long, r As Shape, k As Variant
    On Error Resume Next
    Set c = Made(ws)
    Set s = c.SeriesCollection(1)
    For i = 1 To 54
        s.Format.Fill.Patterned i: Er
        Ps i, s.Interior.Pattern, s.Interior.ColorIndex, s.Interior.PatternColorIndex: Er
    Next
    Set r = ws.Shapes.AddShape(msoShapeRectangle, 10, 10, 50, 50)
    For Each k In Array(-4126, -4125, -4124, 17, 18, 16, 9)
        r.DrawingObject.Interior.Color = RGB(10, 20, 30): r.DrawingObject.Interior.Pattern = k: Er
        Ps k, r.Fill.Pattern, r.DrawingObject.Interior.Pattern, r.DrawingObject.Interior.Color, r.DrawingObject.Interior.PatternColor, r.Fill.ForeColor.RGB, r.Fill.BackColor.RGB: Er
    Next
    AllPatterns = Done()
End Function
