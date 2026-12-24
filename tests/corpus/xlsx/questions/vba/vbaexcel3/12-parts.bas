' The parts of a chart around its series: axes, titles, legend, areas, walls, the data table; layouts, styles, elements, and where things stand.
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

Private Sub Tell(a As Axis)
    Q a, "Type", "AxisGroup", "HasTitle", "HasMajorGridlines", "HasMinorGridlines", "ReversePlotOrder", "Crosses", "CrossesAt", "MajorTickMark", "MinorTickMark", "TickLabelPosition"
    Q a, "MinimumScale", "MaximumScale", "MajorUnit", "MinorUnit", "MinimumScaleIsAuto", "MaximumScaleIsAuto", "MajorUnitIsAuto", "MinorUnitIsAuto", "ScaleType", "LogBase", "DisplayUnit", "DisplayUnitCustom", "HasDisplayUnitLabel"
    Q a, "AxisBetweenCategories", "TickLabelSpacing", "TickLabelSpacingIsAuto", "TickMarkSpacing", "CategoryType", "BaseUnit", "BaseUnitIsAuto", "MajorUnitScale", "MinorUnitScale", "CategoryNames"
End Sub

Function AxesTold() As String
    Dim ws As Worksheet, c As Chart, k As Variant, t1 As Long, g As Long
    On Error Resume Next
    For Each k In Array(51, 57, 65, 1, -4169, 15, -4151, 5, 54, -4100, 83, 85, 53)
        Set c = Nothing
        Set c = Made(ws, CLng(k))
        T "# " & k
        P c.Axes.Count: Er
        For t1 = 1 To 3
            For g = 1 To 2
                P c.HasAxis(t1, g): Er
                If c.HasAxis(t1, g) Then Tell c.Axes(t1, g): Er
                Err.Clear
            Next
        Next
        Q c.Axes(xlValue).TickLabels, "NumberFormat", "NumberFormatLinked", "Orientation", "Offset", "Alignment", "MultiLevel", "Depth", "ReadingOrder", "Name": Er
        Q c.Axes(xlCategory).TickLabels, "NumberFormat", "NumberFormatLinked", "Orientation", "Offset", "Alignment", "MultiLevel", "Depth": Er
        Q c.Axes(xlValue).TickLabels.Font, "Size", "Name", "Bold", "Color", "ColorIndex": Er
        Q c.Axes(xlValue).Border, "LineStyle", "Weight", "Color", "ColorIndex": Er
        Q c.Axes(xlValue).MajorGridlines.Border, "LineStyle", "Weight", "Color", "ColorIndex": Er
        Q c.Axes(xlValue).Format.Line, "Visible", "Weight": Er
    Next
    AxesTold = Done()
End Function

Function AxesSet() As String
    Dim ws As Worksheet, c As Chart, v As Axis, x As Axis, i As Long
    On Error Resume Next
    Set c = Made(ws)
    Set v = c.Axes(xlValue): Set x = c.Axes(xlCategory)
    v.MinimumScale = 10: P v.MinimumScale: P v.MinimumScaleIsAuto: P v.MaximumScale: P v.MajorUnit
    v.MaximumScale = 90: P v.MaximumScale: P v.MajorUnit: P v.MinorUnit
    v.MaximumScale = 5: P v.MaximumScale: P v.MinimumScale
    v.MajorUnit = 25: P v.MajorUnit: P v.MinorUnit
    v.MajorUnit = 0: P v.MajorUnit
    v.MajorUnit = -3: P v.MajorUnit
    v.MinorUnit = 30: P v.MinorUnit: P v.MajorUnit
    v.MinorUnit = 5: P v.MinorUnit
    v.MinimumScaleIsAuto = True: v.MaximumScaleIsAuto = True: v.MajorUnitIsAuto = True: v.MinorUnitIsAuto = True
    Tell v
    v.ScaleType = xlScaleLogarithmic: P v.ScaleType: P v.LogBase
    Tell v
    v.LogBase = 2: P v.LogBase: P v.MaximumScale: P v.MajorUnit
    v.LogBase = 1: P v.LogBase
    v.LogBase = 1001: P v.LogBase
    v.ScaleType = xlScaleLinear: P v.ScaleType: P v.LogBase
    v.ReversePlotOrder = True: P v.ReversePlotOrder: P x.TickLabelPosition
    v.Crosses = xlMaximum: P v.Crosses: P v.CrossesAt: P x.Crosses
    v.Crosses = xlMinimum: P v.Crosses: P v.CrossesAt
    v.CrossesAt = 33: P v.CrossesAt: P v.Crosses
    v.Crosses = xlAutomatic: P v.Crosses: P v.CrossesAt
    x.CrossesAt = 2: P x.CrossesAt: P x.Crosses
    x.Crosses = xlMaximum: P x.Crosses: P x.CrossesAt
    For i = 1 To 4
        v.MajorTickMark = Array(xlNone, xlCross, xlInside, xlOutside)(i - 1): P v.MajorTickMark
        v.TickLabelPosition = Array(xlNone, xlHigh, xlLow, xlNextToAxis)(i - 1): P v.TickLabelPosition
    Next
    v.MajorTickMark = 77: P v.MajorTickMark
    v.HasMinorGridlines = True: P v.HasMinorGridlines: P v.MinorGridlines.Border.Color: P v.MinorGridlines.Format.Line.Weight
    v.HasMajorGridlines = False: P v.HasMajorGridlines: P v.MajorGridlines.Name
    v.DisplayUnit = xlThousands: P v.DisplayUnit: P v.DisplayUnitCustom: P v.HasDisplayUnitLabel: P v.DisplayUnitLabel.Text: P v.DisplayUnitLabel.Caption
    v.DisplayUnitCustom = 50: P v.DisplayUnit: P v.DisplayUnitCustom: P v.DisplayUnitLabel.Text
    v.HasDisplayUnitLabel = False: P v.HasDisplayUnitLabel
    v.DisplayUnit = xlNone: P v.DisplayUnit: P v.DisplayUnitCustom: P v.HasDisplayUnitLabel
    v.TickLabels.NumberFormat = "0.0": P v.TickLabels.NumberFormat: P v.TickLabels.NumberFormatLinked: P v.TickLabels.NumberFormatLocal
    v.TickLabels.NumberFormatLinked = True: P v.TickLabels.NumberFormat
    x.TickLabels.Orientation = 45: P x.TickLabels.Orientation
    x.TickLabels.Orientation = xlUpward: P x.TickLabels.Orientation
    x.TickLabels.Orientation = xlTickLabelOrientationAutomatic: P x.TickLabels.Orientation
    x.TickLabels.Orientation = 91: P x.TickLabels.Orientation
    x.TickLabels.Offset = 300: P x.TickLabels.Offset
    x.TickLabels.Offset = 1001: P x.TickLabels.Offset
    x.TickLabels.Alignment = xlLeft: P x.TickLabels.Alignment
    x.TickLabelSpacing = 2: P x.TickLabelSpacing: P x.TickLabelSpacingIsAuto
    x.TickLabelSpacing = 0: P x.TickLabelSpacing
    x.TickLabelSpacingIsAuto = True: P x.TickLabelSpacing: P x.TickLabelSpacingIsAuto
    x.TickMarkSpacing = 3: P x.TickMarkSpacing
    x.AxisBetweenCategories = False: P x.AxisBetweenCategories
    x.MinimumScale = 1: P x.MinimumScale
    v.AxisBetweenCategories = True: P v.AxisBetweenCategories
    x.CategoryNames = Array("a", "b", "c", "d"): P x.CategoryNames: P c.SeriesCollection(1).Formula
    x.CategoryNames = ws.Range("A3:A5"): P c.SeriesCollection(2).Formula
    x.TickLabels.Font.Size = 15: P x.TickLabels.Font.Size
    v.Border.Color = vbRed: P v.Border.Color: P v.Border.LineStyle: P v.Format.Line.Visible
    v.Delete: P c.HasAxis(xlValue)
    P v.Type
    c.HasAxis(xlValue) = True: P c.HasAxis(xlValue): P c.Axes(xlValue).HasMajorGridlines
    c.HasAxis(xlCategory, xlSecondary) = True: P c.HasAxis(xlCategory, xlSecondary)
    AxesSet = Done()
End Function

Function Dates() As String
    Dim ws As Worksheet, c As Chart, x As Axis, i As Long, k As Variant
    On Error Resume Next
    For Each k In Array(1, 7, 31, 92, 365)
        Set c = Made(ws)
        For i = 0 To 3
            ws.Cells(i + 2, 1).Value = DateSerial(2026, 1, 5) + i * k
        Next
        T "# " & k
        Set x = c.Axes(xlCategory)
        Tell x
        P x.TickLabels.NumberFormat
        x.CategoryType = xlTimeScale: P x.CategoryType: P x.BaseUnit: P x.MajorUnit: P x.MajorUnitScale
        x.BaseUnit = xlMonths: P x.BaseUnit: P x.BaseUnitIsAuto: P x.MinimumScale: P x.MaximumScale: P x.MajorUnit: P x.MajorUnitScale
        x.MajorUnit = 2: P x.MajorUnit: P x.MajorUnitIsAuto: P x.MajorUnitScale
        x.MajorUnitScale = xlYears: P x.MajorUnitScale
        x.MinimumScale = DateSerial(2025, 12, 1): P x.MinimumScale: P x.MinimumScaleIsAuto
        x.CategoryType = xlCategoryScale: P x.CategoryType: P x.MinimumScale: P x.BaseUnit
        x.CategoryType = xlAutomaticScale: P x.CategoryType
    Next
    Dates = Done()
End Function

' The scale Excel finds for the values: smallest, largest, step.
Function Scales() As String
    Dim ws As Worksheet, c As Chart, k As Variant, h As Variant, i As Long
    On Error Resume Next
    For Each h In Array(120, 240, 480)
        Set c = Made(ws, xlLine, "A1:B5")
        ws.ChartObjects(1).Height = h
        For Each k In Array("1;2;3;4", "0;0;0;0", "5;5;5;5", "-5;3;8;2", "100;101;102;103", "0.1;0.15;0.2;0.17", "-20;-30;-25;-22", "1000;5000;123456;7", "95;100;98;99", "0.0001;0.0003;0.0002;0", "33;66;99;133", "1e10;3e10;2e10;2.5e10", "-0.5;0.5;0.2;0.1", "17;18;19;20")
            For i = 0 To 3
                ws.Cells(i + 2, 2).Value = Val(Split(k, ";")(i))
            Next
            With c.Axes(xlValue)
                Ps k, .MinimumScale, .MaximumScale, .MajorUnit, .MinorUnit: Er
            End With
        Next
    Next
    Scales = Done()
End Function

Function Titles() As String
    Dim ws As Worksheet, c As Chart, a As Variant, o As Object
    On Error Resume Next
    Set c = Made(ws)
    P c.HasTitle: P c.ChartTitle.Text: Er
    c.HasTitle = True: P c.HasTitle: P c.ChartTitle.Text: Er
    Q c.ChartTitle, "Name", "Text", "Caption", "Position", "IncludeInLayout", "Orientation", "HorizontalAlignment", "VerticalAlignment", "ReadingOrder", "AutoScaleFont", "Shadow", "Formula", "FormulaR1C1"
    Q c.ChartTitle.Font, "Size", "Name", "Bold", "Italic", "Color", "ColorIndex", "Underline", "Strikethrough", "Superscript", "FontStyle", "Background"
    c.ChartTitle.Text = "Sold in" & vbLf & "2026": P c.ChartTitle.Text: P Len(c.ChartTitle.Text): P c.ChartTitle.Characters.Count: P c.ChartTitle.Characters(1, 4).Text
    c.ChartTitle.Characters(1, 4).Font.Bold = True: P c.ChartTitle.Font.Bold: P c.ChartTitle.Characters(1, 4).Font.Bold: P c.ChartTitle.Characters(6, 2).Font.Bold
    c.ChartTitle.Characters(1, 4).Font.Color = vbRed: P c.ChartTitle.Font.Color: P c.ChartTitle.Characters(2, 1).Font.Color
    c.ChartTitle.Characters(1, 4).Text = "Bought": P c.ChartTitle.Text
    c.ChartTitle.Font.Size = 20: P c.ChartTitle.Font.Size: P c.ChartTitle.Format.TextFrame2.TextRange.Font.Size
    c.ChartTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(0, 100, 0): P c.ChartTitle.Font.Color
    P c.ChartTitle.Format.TextFrame2.TextRange.Text
    c.ChartTitle.Orientation = 30: P c.ChartTitle.Orientation
    c.ChartTitle.Orientation = xlHorizontal: P c.ChartTitle.Orientation
    c.ChartTitle.Position = xlChartElementPositionCustom: P c.ChartTitle.Position
    c.ChartTitle.IncludeInLayout = False: P c.ChartTitle.IncludeInLayout
    c.ChartTitle.Formula = "=Data!$B$1": P c.ChartTitle.Text: P c.ChartTitle.Formula: P c.ChartTitle.FormulaR1C1: P c.ChartTitle.FormulaLocal
    ws.Range("B1").Value = "Changed": P c.ChartTitle.Text
    c.ChartTitle.Text = "=Data!R1C3": P c.ChartTitle.Text: P c.ChartTitle.Formula
    c.ChartTitle.Caption = "Plain": P c.ChartTitle.Text: P c.ChartTitle.Formula
    c.ChartTitle.Text = "": P c.ChartTitle.Text: P c.HasTitle
    c.ChartTitle.Text = String(300, "x"): P Len(c.ChartTitle.Text)
    c.ChartTitle.Delete: P c.HasTitle
    c.HasTitle = True: P c.ChartTitle.Text
    c.HasTitle = False: P c.HasTitle
    For Each a In Array(xlCategory, xlValue)
        P c.Axes(a).HasTitle
        P c.Axes(a).AxisTitle.Text: Er
        c.Axes(a).HasTitle = True: P c.Axes(a).AxisTitle.Text: Er
        Set o = c.Axes(a).AxisTitle
        Q o, "Name", "Orientation", "Position", "IncludeInLayout", "HorizontalAlignment", "VerticalAlignment"
        Q o.Font, "Size", "Bold", "Color"
        o.Caption = "Named": P o.Text
        o.Orientation = xlHorizontal: P o.Orientation
        o.Orientation = xlUpward: P o.Orientation
        o.Orientation = 90: P o.Orientation
        c.Axes(a).HasTitle = False: P c.Axes(a).HasTitle
    Next
    Set c = Made(ws, xlColumnClustered, "A1:B5")
    P c.HasTitle: P c.ChartTitle.Text: Er
    c.SeriesCollection(1).Name = "Else": P c.ChartTitle.Text: Er
    Titles = Done()
End Function

Function LegendOf() As String
    Dim ws As Worksheet, c As Chart, l As Legend, p1 As Variant, k As Variant
    On Error Resume Next
    For Each k In Array(51, 5, 65, 83)
        Set c = Nothing
        Set c = Made(ws, CLng(k))
        T "# " & k
        P c.HasLegend
        P c.Legend.Position: Er
        c.HasLegend = True: P c.HasLegend
        Set l = Nothing
        Set l = c.Legend: Er
        Q l, "Name", "Position", "IncludeInLayout", "AutoScaleFont", "Shadow": Er
        Q l.Font, "Size", "Bold", "Color", "Name": Er
        Q l.Interior, "ColorIndex", "Pattern": Er
        Q l.Border, "LineStyle", "ColorIndex": Er
        P l.LegendEntries.Count: Er
        For Each p1 In Array(xlLegendPositionTop, xlLegendPositionBottom, xlLegendPositionLeft, xlLegendPositionRight, xlLegendPositionCorner, xlLegendPositionCustom, 5)
            l.Position = p1: P l.Position
        Next
        Q l.LegendEntries(1).LegendKey, "MarkerStyle", "MarkerSize", "InvertIfNegative", "Smooth", "Shadow": Er
        Q l.LegendEntries(1).LegendKey.Interior, "Color", "ColorIndex": Er
        Q l.LegendEntries(1).Font, "Size", "Bold": Er
        l.LegendEntries(1).Font.Bold = True: Er
        P l.LegendEntries(1).Font.Bold: Er
        P l.Font.Bold: Er
        l.LegendEntries(1).LegendKey.Interior.Color = vbRed: Er
        P c.SeriesCollection(1).Interior.Color: Er
        l.LegendEntries(2).Delete: Er
        P l.LegendEntries.Count: Er
        P l.LegendEntries(9).Index: Er
        l.IncludeInLayout = False: Er
        P l.IncludeInLayout: Er
        l.Left = 20: l.Top = 30: Er
        P l.Position: Er
        l.Delete: Er
        P c.HasLegend
        c.HasLegend = True: P c.Legend.LegendEntries.Count: P c.Legend.Position: Er
    Next
    LegendOf = Done()
End Function

Private Sub Area(o As Object)
    Q o.Interior, "Color", "ColorIndex", "Pattern"
    Q o.Border, "LineStyle", "Weight", "Color", "ColorIndex"
    Q o.Format.Fill, "Visible", "Type", "Transparency"
    Q o.Format.Fill.ForeColor, "RGB", "ObjectThemeColor", "Brightness"
    Q o.Format.Line, "Visible", "Weight", "DashStyle"
    Q o.Format.Line.ForeColor, "RGB", "ObjectThemeColor", "Brightness"
End Sub

Function Areas() As String
    Dim ws As Worksheet, c As Chart, o As Object, i As Long
    On Error Resume Next
    Set c = Made(ws)
    Q c.ChartArea, "Name", "RoundedCorners", "Shadow", "AutoScaleFont"
    Q c.ChartArea.Font, "Size", "Name", "Bold", "Color", "FontStyle"
    Q c.PlotArea, "Name", "Position"
    For i = 1 To 2
        If i = 1 Then Set o = c.ChartArea Else Set o = c.PlotArea
        Area o
        o.Interior.Color = RGB(250, 240, 230): P o.Interior.Color: P o.Format.Fill.ForeColor.RGB: P o.Interior.ColorIndex
        o.Interior.ColorIndex = xlNone: P o.Interior.ColorIndex: P o.Format.Fill.Visible
        o.Interior.ColorIndex = xlAutomatic: P o.Interior.ColorIndex: P o.Interior.Color
        o.Format.Fill.ForeColor.ObjectThemeColor = msoThemeColorAccent2: P o.Interior.Color: P o.Format.Fill.Visible
        o.Format.Fill.Visible = msoFalse: P o.Interior.ColorIndex: P o.Interior.Color
        o.Border.LineStyle = xlContinuous: P o.Border.LineStyle: P o.Border.Color: P o.Format.Line.Visible
        o.Border.Color = vbBlue: P o.Border.Color: P o.Border.Weight
        o.Border.Weight = xlMedium: P o.Border.Weight: P o.Format.Line.Weight
        o.Border.LineStyle = xlNone: P o.Border.LineStyle: P o.Format.Line.Visible
        o.Format.Line.Weight = 6: P o.Format.Line.Weight: P o.Format.Line.Visible: P o.Border.Weight
        o.ClearFormats: Er
        Area o
    Next
    c.ChartArea.Font.Size = 13: P c.ChartArea.Font.Size: P c.Axes(xlValue).TickLabels.Font.Size: P c.Legend.Font.Size: Er
    c.HasTitle = True: P c.ChartTitle.Font.Size
    c.ChartArea.Font.Bold = True: P c.ChartTitle.Font.Bold: P c.Axes(xlValue).TickLabels.Font.Bold
    c.ChartArea.RoundedCorners = True: P c.ChartArea.RoundedCorners: P ws.ChartObjects(1).RoundedCorners
    ws.ChartObjects(1).RoundedCorners = False: P c.ChartArea.RoundedCorners
    ws.ChartObjects(1).Shadow = True: P ws.ChartObjects(1).Shadow: P c.ChartArea.Shadow
    Q ws.ChartObjects(1).Interior, "Color", "ColorIndex": Er
    Q ws.ChartObjects(1).Border, "LineStyle", "Color": Er
    c.ChartArea.ClearContents: P c.SeriesCollection.Count
    Areas = Done()
End Function

' What a chart shows, in one line: title, legend, labels, axes, table, lines, areas.
Private Function State(c As Chart) As String
    Dim s As String, a As Long, g As Long
    On Error Resume Next
    If c.HasTitle Then s = "title" & IIf(c.ChartTitle.IncludeInLayout, "", " over")
    If c.HasLegend Then s = s & " legend " & c.Legend.Position & IIf(c.Legend.IncludeInLayout, "", " over")
    If c.SeriesCollection(1).HasDataLabels Then s = s & " labels " & c.SeriesCollection(1).DataLabels.Position & IIf(c.SeriesCollection(1).DataLabels.ShowValue, "v", "") & IIf(c.SeriesCollection(1).DataLabels.ShowPercentage, "p", "") & IIf(c.SeriesCollection(1).DataLabels.ShowCategoryName, "c", "") & IIf(c.SeriesCollection(1).DataLabels.ShowSeriesName, "s", "")
    For a = 1 To 3
        For g = 1 To 2
            If c.HasAxis(a, g) Then
                If Err.Number = 0 Then
                    s = s & " axis " & a & g & ":" & c.Axes(a, g).TickLabelPosition
                    If c.Axes(a, g).ReversePlotOrder Then s = s & "r"
                    If c.Axes(a, g).HasMajorGridlines Then s = s & "G"
                    If c.Axes(a, g).HasMinorGridlines Then s = s & "g"
                    If c.Axes(a, g).HasTitle Then s = s & "t" & c.Axes(a, g).AxisTitle.Orientation
                    If a = 2 Then s = s & "u" & c.Axes(a, g).DisplayUnit & IIf(c.Axes(a, g).ScaleType = xlScaleLogarithmic, "log", "")
                End If
            End If
            Err.Clear
        Next
    Next
    If c.HasDataTable Then s = s & " table" & IIf(c.DataTable.ShowLegendKey, " with keys", "")
    If c.SeriesCollection(1).Trendlines.Count > 0 Then s = s & " trend " & c.SeriesCollection(1).Trendlines(1).Type & " " & c.SeriesCollection(1).Trendlines(1).Forward
    If c.SeriesCollection(1).HasErrorBars Then s = s & " bars"
    If c.ChartGroups(1).HasDropLines Then s = s & " drop"
    If c.ChartGroups(1).HasHiLoLines Then s = s & " hilo"
    If c.ChartGroups(1).HasSeriesLines Then s = s & " lines"
    If c.ChartGroups(1).HasUpDownBars Then s = s & " updown"
    Err.Clear
    s = s & " gap " & c.ChartGroups(1).GapWidth & " " & c.ChartGroups(1).Overlap
    s = s & " plot " & c.PlotArea.Interior.ColorIndex
    State = s
End Function

Function Elements() As String
    Dim ws As Worksheet, c As Chart, k As Variant, i As Variant, s As String, was As String, now1 As String
    On Error Resume Next
    For Each k In Array(51, 65, 5, 54)
        Set c = Nothing
        Set c = Made(ws, CLng(k))
        T "# " & k & " " & State(c)
        was = State(c)
        For Each i In Array(2, 1, 0, 101, 102, 103, 104, 105, 106, 100, 201, 202, 203, 204, 205, 206, 207, 208, 209, 210, 211, 200, 301, 302, 303, 304, 305, 300, 306, 307, 308, 309, 310, 311, 312, 313, 314, 315, 316, 317, 318, 319, 320, 321, 322, 323, 324, 325, 326, 327, 328, 329, 330, 331, 332, 333, 334, 335, 336, 337, 338, 339, 340, 341, 342, 343, 344, 345, 346, 347, 348, 349, 350, 351, 352, 353, 354, 355, 356, 357, 358, 359, 360, 361, 362, 363, 364, 365, 366, 367, 368, 369, 370, 371, 372, 373, 374, 375, 376, 377, 378, 379, 380, 501, 502, 500, 601, 602, 603, 604, 600, 701, 702, 703, 700, 801, 802, 803, 804, 800, 901, 900, 1001, 1000, 1101, 1100, 1201, 1200)
            Err.Clear
            c.SetElement i
            s = i & IIf(Err.Number <> 0, " E" & Err.Number, "")
            Err.Clear
            now1 = State(c)
            If now1 <> was Then s = s & " " & now1
            was = now1
            T s
        Next
    Next
    Elements = Done()
End Function

Function Layouts() As String
    Dim ws As Worksheet, c As Chart, k As Variant, i As Long
    On Error Resume Next
    For Each k In Array(51, 57, 65, 5, 1, -4169, 15, -4120, -4151, 54, 88)
        T "# " & k
        For i = 1 To 13
            Set c = Nothing
            Set c = Made(ws, CLng(k))
            c.ApplyLayout i
            If Err.Number <> 0 Then
                T i & " E" & Err.Number
                Err.Clear
            Else
                T i & " " & State(c)
            End If
        Next
    Next
    Layouts = Done()
End Function

Function Styles() As String
    Dim ws As Worksheet, c As Chart, i As Variant
    On Error Resume Next
    Set c = Made(ws)
    P c.ChartStyle
    P c.ChartColor: Er
    For Each i In Array(1, 2, 3, 8, 9, 10, 17, 18, 26, 34, 35, 42, 48)
        c.ChartStyle = i: Er
        T i & " " & c.ChartStyle & " " & State(c) & " " & Hex(c.SeriesCollection(1).Interior.Color) & " " & Hex(c.SeriesCollection(3).Interior.Color) & " " & Hex(c.ChartArea.Interior.Color) & " " & c.SeriesCollection(1).Border.LineStyle
    Next
    c.ChartStyle = 0: Er
    c.ChartStyle = 49: Er
    c.ChartStyle = 200: Er
    P c.ChartStyle
    c.ClearToMatchStyle: Er
    P c.ChartStyle
    Styles = Done()
End Function

Function Table() As String
    Dim ws As Worksheet, c As Chart, d As DataTable
    On Error Resume Next
    Set c = Made(ws)
    P c.HasDataTable
    P c.DataTable.ShowLegendKey: Er
    c.HasDataTable = True: P c.HasDataTable
    Set d = c.DataTable
    Q d, "ShowLegendKey", "HasBorderHorizontal", "HasBorderVertical", "HasBorderOutline", "AutoScaleFont"
    Q d.Font, "Size", "Bold", "Color"
    Q d.Border, "LineStyle", "Weight", "Color"
    d.ShowLegendKey = Not d.ShowLegendKey: P d.ShowLegendKey
    d.HasBorderHorizontal = False: d.HasBorderVertical = False: d.HasBorderOutline = False
    Q d, "HasBorderHorizontal", "HasBorderVertical", "HasBorderOutline"
    d.Font.Size = 7: P d.Font.Size
    P State(c)
    d.Delete: P c.HasDataTable
    Set c = Made(ws, xlPie)
    c.HasDataTable = True: P c.HasDataTable
    Set c = Made(ws, xlXYScatter)
    c.HasDataTable = True: P c.HasDataTable
    Table = Done()
End Function

Function Solid() As String
    Dim ws As Worksheet, c As Chart, k As Variant, w As Object
    On Error Resume Next
    For Each k In Array(54, -4100, -4102, 60, -4101, 83, 85)
        Set c = Nothing
        Set c = Made(ws, CLng(k))
        T "# " & k
        Q c, "Rotation", "Elevation", "Perspective", "RightAngleAxes", "AutoScaling", "HeightPercent", "DepthPercent", "GapDepth", "BarShape"
        Q c.Walls, "Name", "Thickness", "PictureType": Er
        Q c.Walls.Interior, "ColorIndex", "Color": Er
        Q c.SideWall, "Name", "Thickness": Er
        Q c.BackWall, "Name", "Thickness": Er
        Q c.Floor, "Name", "Thickness", "PictureType": Er
        Q c.Floor.Interior, "ColorIndex", "Color": Er
        Q c.Floor.Border, "LineStyle", "ColorIndex": Er
        c.Rotation = 40: c.Elevation = 25: P c.Rotation: P c.Elevation
        c.Rotation = 361: P c.Rotation
        c.Rotation = -1: P c.Rotation
        c.Elevation = 91: P c.Elevation
        c.RightAngleAxes = Not c.RightAngleAxes: P c.RightAngleAxes: P c.AutoScaling
        c.Perspective = 50: P c.Perspective
        c.Perspective = 101: P c.Perspective
        c.AutoScaling = False: P c.AutoScaling: P c.HeightPercent
        c.HeightPercent = 80: P c.HeightPercent: P c.AutoScaling
        c.HeightPercent = 4: P c.HeightPercent
        c.DepthPercent = 200: P c.DepthPercent
        c.DepthPercent = 2001: P c.DepthPercent
        c.GapDepth = 70: P c.GapDepth
        c.GapDepth = 501: P c.GapDepth
        c.BarShape = xlCylinder: P c.BarShape: P c.ChartType: P c.SeriesCollection(1).BarShape
        c.Walls.Interior.Color = vbYellow: P c.BackWall.Interior.Color: P c.SideWall.Interior.Color: Er
        c.Walls.Thickness = 10: P c.Walls.Thickness: Er
        c.Floor.Thickness = 5: P c.Floor.Thickness: Er
    Next
    Solid = Done()
End Function

' Where Excel puts things, to the point: pieces it measures itself.
Function Places() As String
    Dim ws As Worksheet, c As Chart, k As Variant, o As Variant
    On Error Resume Next
    For Each k In Array(51, 57, 65, 5, -4169)
        Set c = Nothing
        Set c = Made(ws, CLng(k))
        c.HasTitle = True: c.ChartTitle.Text = "Sold"
        c.HasLegend = True
        T "# " & k
        Ps Round(c.ChartArea.Left), Round(c.ChartArea.Top), Round(c.ChartArea.Width), Round(c.ChartArea.Height): Er
        Ps Round(c.PlotArea.Left), Round(c.PlotArea.Top), Round(c.PlotArea.Width), Round(c.PlotArea.Height): Er
        Ps Round(c.PlotArea.InsideLeft), Round(c.PlotArea.InsideTop), Round(c.PlotArea.InsideWidth), Round(c.PlotArea.InsideHeight): Er
        Ps Round(c.ChartTitle.Left), Round(c.ChartTitle.Top), Round(c.ChartTitle.Width), Round(c.ChartTitle.Height): Er
        Ps Round(c.Legend.Left), Round(c.Legend.Top), Round(c.Legend.Width), Round(c.Legend.Height): Er
        Ps Round(c.Legend.LegendEntries(2).Left), Round(c.Legend.LegendEntries(2).Top): Er
        Ps Round(c.Axes(xlValue).Left), Round(c.Axes(xlValue).Top), Round(c.Axes(xlValue).Width), Round(c.Axes(xlValue).Height): Er
        Ps Round(c.Axes(xlCategory).Left), Round(c.Axes(xlCategory).Top), Round(c.Axes(xlCategory).Width), Round(c.Axes(xlCategory).Height): Er
        Ps Round(c.SeriesCollection(1).Points(2).Left), Round(c.SeriesCollection(1).Points(2).Top), Round(c.SeriesCollection(1).Points(2).Width), Round(c.SeriesCollection(1).Points(2).Height): Er
        c.PlotArea.Left = 40: c.PlotArea.Top = 50: c.PlotArea.Width = 200: c.PlotArea.Height = 120: Er
        Ps Round(c.PlotArea.Left), Round(c.PlotArea.Top), Round(c.PlotArea.Width), Round(c.PlotArea.Height): Er
        P c.PlotArea.Position: Er
        c.PlotArea.InsideLeft = 60: c.PlotArea.InsideTop = 60: c.PlotArea.InsideWidth = 150: c.PlotArea.InsideHeight = 100: Er
        Ps Round(c.PlotArea.InsideLeft), Round(c.PlotArea.InsideTop), Round(c.PlotArea.InsideWidth), Round(c.PlotArea.InsideHeight): Er
        c.ChartTitle.Left = 12: c.ChartTitle.Top = 9: Er
        Ps Round(c.ChartTitle.Left), Round(c.ChartTitle.Top), c.ChartTitle.Position: Er
        c.Legend.Left = 100: c.Legend.Top = 150: c.Legend.Width = 90: c.Legend.Height = 40: Er
        Ps Round(c.Legend.Left), Round(c.Legend.Top), Round(c.Legend.Width), Round(c.Legend.Height): Er
    Next
    Places = Done()
End Function

' Scales by powers.
Function Powers() As String
    Dim ws As Worksheet, c As Chart, k As Variant, b As Variant, i As Long
    On Error Resume Next
    Set c = Made(ws, xlLine, "A1:B5")
    With c.Axes(xlValue)
        For Each b In Array(10, 2, 5, 100)
            .ScaleType = xlScaleLogarithmic: .LogBase = b
            For Each k In Array("1000;5000;20000;50000", "0.02;0.5;3;7", "15;20;30;40", "1;10;100;1000", "3;4;5;6", "0.5;0.6;0.7;0.8", "1e6;2e6;3e6;1e9", "0.001;0.002;0.003;0.004", "10;10;10;10")
                For i = 0 To 3: ws.Cells(i + 2, 2).Value = Val(Split(k, ";")(i)): Next
                Ps b, k, .MinimumScale, .MaximumScale, .MajorUnit, .MinorUnit, c.Axes(xlValue).CrossesAt: Er
            Next
        Next
        .LogBase = 10
        .MajorUnit = 100: P .MajorUnit: P .MinorUnit: P .MaximumScale: Er
        .MajorUnit = 5: P .MajorUnit: Er
        .MajorUnit = 50: P .MajorUnit: Er
        .MajorUnitIsAuto = True
        .MinorUnit = 100: P .MinorUnit: P .MajorUnit: Er
        .MinimumScale = 5: P .MinimumScale: P .MaximumScale: Er
        .MinimumScale = -5: P .MinimumScale: Er
        .MinimumScale = 0: P .MinimumScale: Er
        .MaximumScale = 5000: P .MaximumScale: Er
        .MinimumScaleIsAuto = True: P .MinimumScale: Er
    End With
    Powers = Done()
End Function

' Days that lie unevenly.
Function Uneven() As String
    Dim ws As Worksheet, c As Chart, x As Axis, k As Variant, i As Long, d As Variant
    On Error Resume Next
    For Each k In Array("5.1.2026;7.1.2026;20.1.2026;3.3.2026", "3.3.2026;5.1.2026;20.1.2026;7.1.2026", "31.1.2026;28.2.2026;31.3.2026;30.4.2026", "1.1.2024;1.1.2025;1.1.2026;1.1.2027", "5.1.2026;5.1.2026;6.1.2026;6.1.2026", "1.1.2026;29.1.2026;1.3.2026;1.6.2026")
        Set c = Made(ws)
        For i = 0 To 3
            d = Split(Split(k, ";")(i), ".")
            ws.Cells(i + 2, 1).Value = DateSerial(d(2), d(1), d(0))
        Next
        T CStr(k)
        Set x = c.Axes(xlCategory)
        Ps x.BaseUnit, x.BaseUnitIsAuto, x.MinimumScale, x.MaximumScale, x.MajorUnit, x.MajorUnitScale, x.MinorUnit: Er
        P x.CategoryNames: Er
        P c.SeriesCollection(1).XValues: Er
        x.CategoryType = xlTimeScale: Er
        Ps x.BaseUnit, x.BaseUnitIsAuto, x.MajorUnit: Er
        x.BaseUnit = xlDays: Ps x.BaseUnit, x.BaseUnitIsAuto, x.MinimumScale: Er
        x.BaseUnitIsAuto = True: Ps x.BaseUnit, x.BaseUnitIsAuto: Er
        x.MajorUnit = 3: Ps x.MajorUnit, x.MajorUnitScale, x.TickLabelSpacing: Er
    Next
    Uneven = Done()
End Function

' How many steps scales by powers have, by the height of the chart.
Function Steps() As String
    Dim ws As Worksheet, c As Chart, h As Variant, n As Long, b As Variant, s As String
    On Error Resume Next
    Set c = Made(ws, xlLine, "A1:B5")
    c.Axes(xlValue).ScaleType = xlScaleLogarithmic
    For Each b In Array(2, 10)
        c.Axes(xlValue).LogBase = b
        For Each h In Array(100, 150, 200, 300, 450)
            c.Parent.Height = h
            s = b & " " & h & " " & Round(c.PlotArea.InsideHeight) & ":"
            For n = 3 To 40
                ws.Range("B2:B5").Value = b ^ n
                s = s & " " & Round(Log(c.Axes(xlValue).MajorUnit) / Log(b))
            Next
            T s: Er
        Next
    Next
    Steps = Done()
End Function

' How many days, months and years lie between two labels, by the width of the chart.
Function Spans() As String
    Dim ws As Worksheet, c As Chart, x As Axis, w As Variant, n As Variant, u As Variant, s As String, f As Variant
    On Error Resume Next
    Set c = Made(ws, xlLine, "A1:B5")
    Set x = c.Axes(xlCategory)
    For Each f In Array("dd.mm.yyyy", "d")
        ws.Range("A2:A5").NumberFormat = f
        For Each w In Array(200, 360, 600)
            c.Parent.Width = w
            For Each u In Array("d", "m", "yyyy")
                s = f & " " & w & " " & Round(c.PlotArea.InsideWidth) & " " & u & ":"
                For Each n In Array(2, 3, 4, 5, 6, 8, 10, 12, 15, 18, 21, 25, 30, 35, 40, 50, 60, 70, 80, 90, 100, 120, 150, 180, 200, 250, 300, 365, 400, 500, 730, 1000)
                    ws.Range("A2").Value = DateSerial(2000, 1, 1): ws.Range("A3").Value = DateAdd(u, 1, DateSerial(2000, 1, 1))
                    ws.Range("A4").Value = DateAdd(u, n - 1, DateSerial(2000, 1, 1)): ws.Range("A5").Value = DateAdd(u, n, DateSerial(2000, 1, 1))
                    s = s & " " & n & "=" & x.MajorUnit & Mid("dmy", x.MajorUnitScale + 1, 1)
                Next
                T s: Er
            Next
        Next
    Next
    Spans = Done()
End Function
