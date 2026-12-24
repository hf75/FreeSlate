' Charts made as the recorder and users make them: where they stand, what they are called, which data they show.
Option Explicit

' Quarters by regions in A1:D5 of a new sheet.
Private Function Told(ws As Worksheet) As Range
    Dim r As Long, c As Long
    Set ws = Fresh
    ws.Range("B1").Value = "North": ws.Range("C1").Value = "South": ws.Range("D1").Value = "West"
    For r = 2 To 5
        ws.Cells(r, 1).Value = "Q" & (r - 1)
        For c = 2 To 4
            ws.Cells(r, c).Value = r * 10 + c * c
        Next
    Next
    Set Told = ws.Range("A1:D5")
End Function

Function Recorded() As String
    Dim ws As Worksheet
    On Error Resume Next
    Told(ws).Select
    ActiveSheet.Shapes.AddChart2(201, xlColumnClustered).Select
    Q Selection, "Name"
    P TypeName(Selection)
    ActiveChart.SetSourceData Source:=Range("Data!$A$1:$D$5")
    P TypeName(ActiveChart)
    P ActiveChart.Name
    P TypeName(ActiveChart.Parent)
    P TypeName(ActiveChart.Parent.Parent)
    Q ActiveChart.Parent, "Name", "Index", "Width", "Height", "Placement", "Locked", "PrintObject", "Visible", "ProtectChartObject", "RoundedCorners", "Shadow", "Enabled", "ZOrder", "TopLeftCell"
    Q ActiveChart, "ChartType", "ChartStyle", "HasTitle", "HasLegend", "HasDataTable", "PlotBy", "PlotVisibleOnly", "DisplayBlanksAs", "SizeWithWindow", "Visible"
    Q ActiveChart, "BarShape", "RightAngleAxes", "AutoScaling", "Rotation", "Elevation", "Perspective", "HeightPercent", "DepthPercent", "GapDepth", "Subtype", "Type"
    Q ActiveChart, "ProtectContents", "ProtectData", "ProtectFormatting", "ProtectSelection", "ShowAllFieldButtons", "ShowDataLabelsOverMaximum", "AutoFormat", "ShowWindow", "HasPivotFields", "CodeName", "Index"
    P ActiveChart.ChartTitle.Text: Er
    ActiveChart.ChartTitle.Select: Er
    P TypeName(Selection)
    ActiveChart.ChartTitle.Text = "Sales"
    P ActiveChart.ChartTitle.Text
    P ActiveChart.ChartTitle.Caption
    ActiveChart.FullSeriesCollection(1).Select: Er
    P TypeName(Selection)
    P ActiveChart.SeriesCollection.Count
    P ActiveChart.FullSeriesCollection(2).Name
    P ActiveChart.SeriesCollection(3).Formula
    ActiveSheet.Range("G1").Select
    P ActiveChart Is Nothing
    ActiveSheet.ChartObjects("Diagramm 1").Activate: Er
    P ActiveChart.Name: Er
    ActiveSheet.ChartObjects("Chart 1").Activate: Er
    P ActiveChart.Name: Er
    ActiveChart.PlotArea.Select: Er
    P TypeName(Selection)
    ActiveSheet.ChartObjects(1).Delete
    P ActiveChart Is Nothing
    P ActiveSheet.ChartObjects.Count
    Recorded = Done()
End Function

Function Added() As String
    Dim ws As Worksheet, o As ChartObject, c As Chart, s As Shape
    On Error Resume Next
    Told ws
    ws.Range("H20").Select
    Set o = ws.ChartObjects.Add(100, 50, 300, 200)
    Q o, "Name", "Index", "Left", "Top", "Width", "Height"
    Q o.Chart, "Name", "ChartType", "HasTitle", "HasLegend"
    P o.Chart.SeriesCollection.Count
    o.Chart.SetSourceData ws.Range("A1:D5")
    Q o.Chart, "ChartType", "HasTitle", "HasLegend", "PlotBy", "ChartStyle"
    P o.Chart.SeriesCollection.Count
    P o.Chart.SeriesCollection(1).Formula
    o.Chart.SetSourceData ws.Range("A1:D5"), xlRows
    P o.Chart.PlotBy
    P o.Chart.SeriesCollection.Count
    P o.Chart.SeriesCollection(1).Formula
    o.Chart.PlotBy = xlColumns
    P o.Chart.SeriesCollection.Count
    o.Chart.SetSourceData ws.Range("A1:B5")
    P o.Chart.SeriesCollection.Count
    P o.Chart.SeriesCollection(1).Formula
    Q o.Chart, "HasTitle", "HasLegend"
    o.Chart.SetSourceData ws.Range("B2:D3")
    P o.Chart.SeriesCollection.Count
    P o.Chart.PlotBy
    P o.Chart.SeriesCollection(1).Formula
    Set s = ws.Shapes.AddChart
    Q s, "Name", "Type", "HasChart", "Width", "Height"
    Q s.Chart, "ChartType", "ChartStyle", "HasTitle", "HasLegend"
    P s.Chart.SeriesCollection.Count
    ws.Range("B3").Select
    Set s = ws.Shapes.AddChart(xlLine, 10, 100, 200, 150)
    Q s, "Name", "Left", "Top", "Width", "Height"
    Q s.Chart, "ChartType", "ChartStyle", "HasTitle", "HasLegend"
    P s.Chart.SeriesCollection.Count
    P s.Chart.SeriesCollection(1).Formula: Er
    Set s = ws.Shapes.AddChart2(-1, xlPie, 10, 10, 200, 150)
    Q s, "Name", "Left", "Top", "Width", "Height"
    Q s.Chart, "ChartType", "ChartStyle", "HasTitle", "HasLegend"
    P s.Chart.SeriesCollection.Count
    Set s = ws.Shapes.AddChart2(, xlXYScatter)
    Q s.Chart, "ChartType", "ChartStyle", "HasTitle", "HasLegend"
    P s.Chart.SeriesCollection.Count
    P s.Chart.SeriesCollection(1).Formula: Er
    Set s = ws.Shapes.AddChart2(227, xlLine, , , , , True)
    Q s.Chart, "ChartType", "ChartStyle", "HasTitle", "HasLegend"
    P ws.ChartObjects.Count
    P ws.Shapes.Count
    P ws.ChartObjects(2).Name
    P ws.ChartObjects("Chart 3").Index: Er
    P ws.ChartObjects("Diagramm 3").Index: Er
    ws.ChartObjects(1).Name = "Mine"
    P ws.ChartObjects("Mine").Name: Er
    P ws.ChartObjects(1).Chart.Name
    P ws.ChartObjects(99).Name: Er
    P ws.ChartObjects("None").Name: Er
    P ws.ChartObjects(Array(1, 2)).Count: Er
    For Each o In ws.ChartObjects
        T o.Name
    Next
    P ws.ChartObjects(1).Chart.ChartArea.Width
    P ws.ChartObjects(1).ShapeRange.Count
    ws.ChartObjects.Delete
    P ws.ChartObjects.Count
    Added = Done()
End Function

' The kinds of charts by their numbers: what is told after setting one.
Function Types() As String
    Dim ws As Worksheet, c As Chart, kinds As Variant, i As Long, s As String
    On Error Resume Next
    Told ws
    Set c = ws.ChartObjects.Add(10, 10, 300, 200).Chart
    c.SetSourceData ws.Range("A1:D5")
    kinds = Array(51, 52, 53, 54, 55, 56, -4100, 57, 58, 59, 60, 61, 62, 4, 63, 64, 65, 66, 67, -4101, 5, -4102, 68, 69, 70, 71, -4169, 72, 73, 74, 75, 1, 76, 77, -4098, 78, 79, -4120, 80, -4151, 81, 82, 83, 84, 85, 86, 15, 87, 92, 93, 94, 95, 96, 97, 98, 99, 100, 101, 102, 103, 104, 105, 106, 107, 108, 109, 110, 111, 112)
    For i = 0 To UBound(kinds)
        Err.Clear
        c.ChartType = kinds(i)
        s = kinds(i) & IIf(Err.Number <> 0, " E" & Err.Number, "")
        Err.Clear
        T s & " " & c.ChartType & " " & c.SeriesCollection.Count & " " & c.SeriesCollection(1).ChartType & " " & c.ChartGroups.Count
        Err.Clear
    Next
    c.ChartType = 9999: Er
    c.ChartType = xlColumnClustered
    c.SeriesCollection(2).ChartType = xlLine
    Ps c.ChartType, c.SeriesCollection(1).ChartType, c.SeriesCollection(2).ChartType: Er
    P c.ChartType: Er
    P c.ChartGroups.Count
    c.SeriesCollection(2).AxisGroup = 2
    Ps c.SeriesCollection(1).AxisGroup, c.SeriesCollection(2).AxisGroup
    P c.HasAxis(xlValue, xlSecondary)
    P c.HasAxis(xlCategory, xlSecondary)
    Types = Done()
End Function

Function Located() As String
    Dim ws As Worksheet, c As Chart, s As Object
    On Error Resume Next
    Told(ws).Select
    Set c = Charts.Add
    P c.Name
    P TypeName(c)
    P TypeName(c.Parent)
    P TypeName(ActiveSheet)
    P TypeName(ActiveChart)
    Q c, "Index", "ChartType", "HasTitle", "HasLegend", "Visible", "CodeName"
    P c.SeriesCollection.Count
    P Charts.Count
    P Sheets.Count
    c.ChartType = xlLineMarkers
    c.SetSourceData Source:=Sheets("Data").Range("A1:B5"), PlotBy:=xlColumns
    P c.SeriesCollection(1).Formula
    Set c = c.Location(Where:=xlLocationAsObject, Name:="Data")
    P c.Name
    P TypeName(c.Parent)
    Q c.Parent, "Name", "Width", "Height"
    P Charts.Count
    P ActiveSheet.Name
    P TypeName(Selection)
    Set c = c.Location(xlLocationAsNewSheet, "Sold")
    P c.Name
    P Charts("Sold").Name
    P Sheets(Sheets.Count).Name
    P TypeName(Sheets("Sold"))
    c.Name = "Again"
    P ActiveSheet.Name
    c.Move After:=Sheets(Sheets.Count)
    P c.Index
    Set s = Sheets.Add(Type:=xlChart)
    P TypeName(s)
    P s.Name
    Application.DisplayAlerts = False
    s.Delete
    c.Delete
    P Charts.Count
    P ws.ChartObjects.Count
    Located = Done()
End Function

Function Wizard() As String
    Dim ws As Worksheet, c As Chart
    On Error Resume Next
    Told ws
    Set c = ws.ChartObjects.Add(100, 50, 300, 200).Chart
    c.ChartWizard Source:=ws.Range("A1:D5"), Gallery:=xlLine, Format:=4, PlotBy:=xlColumns, CategoryLabels:=1, SeriesLabels:=1, HasLegend:=True, Title:="A title", CategoryTitle:="Quarter", ValueTitle:="Sold"
    Er
    Q c, "ChartType", "HasTitle", "HasLegend", "PlotBy"
    P c.ChartTitle.Text
    P c.Axes(xlCategory).HasTitle
    P c.Axes(xlCategory).AxisTitle.Text
    P c.Axes(xlValue).AxisTitle.Text
    P c.SeriesCollection.Count
    P c.SeriesCollection(1).Formula
    c.ChartWizard Gallery:=xlColumn, Title:="": Er
    Q c, "ChartType", "HasTitle", "HasLegend"
    c.ChartWizard HasLegend:=False: Er
    P c.HasLegend
    Wizard = Done()
End Function

Function Copied() As String
    Dim ws As Worksheet, o As Object, c As Chart
    On Error Resume Next
    Told ws
    Set c = ws.ChartObjects.Add(100, 50, 300, 200).Chart
    c.SetSourceData ws.Range("A1:D5")
    Set o = ws.ChartObjects(1).Duplicate
    P TypeName(o)
    Q o, "Name", "Left", "Top", "Width", "Height", "Index"
    P o.Chart.SeriesCollection.Count
    ws.ChartObjects(1).BringToFront
    P ws.ChartObjects(1).Name
    P ws.Shapes(1).Name
    ws.ChartObjects(1).Left = 200: ws.ChartObjects(1).Top = 100: ws.ChartObjects(1).Width = 250.5: ws.ChartObjects(1).Height = 150.25
    Ps Round(ws.ChartObjects(1).Left, 2), Round(ws.ChartObjects(1).Top, 2), Round(ws.ChartObjects(1).Width, 2), Round(ws.ChartObjects(1).Height, 2)
    ws.ChartObjects(1).Placement = xlFreeFloating
    P ws.ChartObjects(1).Placement
    ws.ChartObjects(1).Visible = False
    P ws.ChartObjects(1).Visible
    P ws.ChartObjects.Visible: Er
    ws.ChartObjects.Width = 111
    P ws.ChartObjects(2).Width
    c.ChartArea.ClearContents: Er
    P c.SeriesCollection.Count
    c.ChartArea.Clear: Er
    P c.SeriesCollection.Count
    P c.HasTitle
    c.Refresh: Er
    c.Deselect: Er
    c.Activate: Er
    Copied = Done()
End Function

' The style a kind gets that AddChart2 is given none for.
Function StylesOf() As String
    Dim ws As Worksheet, k As Variant, c As Chart
    On Error Resume Next
    For Each k In Array(51, 52, 53, 54, 55, 60, 57, 58, 60, 4, 63, 65, 66, -4101, 5, 69, -4102, 68, 71, 1, 76, 77, -4098, 78, -4169, 74, 75, 72, 73, 15, 87, -4120, 80, -4151, 81, 82, 83, 85, 92, 99, 88, 89)
        Set c = Nothing
        Told(ws).Select
        Set c = ws.Shapes.AddChart2(-1, k).Chart
        If Not c Is Nothing Then T k & " " & c.ChartType & " " & c.ChartStyle & " " & c.HasTitle & " " & c.HasLegend & " " & c.SeriesCollection.Count
    Next
    StylesOf = Done()
End Function

' A chart made and dressed as the recorder writes it.
Function Dressed() As String
    Dim ws As Worksheet, c As Chart
    On Error Resume Next
    Told(ws).Select
    ActiveSheet.Shapes.AddChart2(227, xlLine).Select: Er
    ActiveChart.SetSourceData Source:=Range("Data!$A$1:$D$5"): Er
    ActiveChart.ChartTitle.Select: Er
    Selection.Caption = "Sales": Er
    ActiveChart.ChartTitle.Format.TextFrame2.TextRange.Characters.Text = "Sales by quarter": Er
    With ActiveChart.ChartTitle.Format.TextFrame2.TextRange.Characters(1, 5).Font
        .BaselineOffset = 0
        .Bold = msoTrue
        .NameComplexScript = "+mn-cs"
        .NameFarEast = "+mn-ea"
        .Fill.Visible = msoTrue
        .Fill.ForeColor.RGB = RGB(89, 89, 89)
        .Fill.Transparency = 0
        .Fill.Solid
        .Size = 14
        .Italic = msoFalse
        .Kerning = 12
        .Name = "+mn-lt"
        .UnderlineStyle = msoNoUnderline
        .Spacing = 0
        .Strike = msoNoStrike
    End With: Er
    P ActiveChart.ChartTitle.Text
    P ActiveChart.ChartTitle.Characters(1, 5).Font.Bold
    P ActiveChart.ChartTitle.Characters(7, 2).Font.Bold
    P ActiveChart.ChartTitle.Font.Size
    ActiveChart.FullSeriesCollection(1).Select: Er
    With Selection.Format.Line
        .Visible = msoTrue
        .ForeColor.ObjectThemeColor = msoThemeColorAccent2
        .ForeColor.TintAndShade = 0
        .ForeColor.Brightness = 0
        .Weight = 2.25
    End With: Er
    P Selection.Border.Color
    P Selection.Format.Line.ForeColor.RGB
    ActiveChart.Axes(xlValue).Select: Er
    ActiveChart.Axes(xlValue).MaximumScale = 80: Er
    ActiveChart.Axes(xlValue).MajorUnit = 20: Er
    Selection.TickLabels.NumberFormat = "#.##0 ""T""": Er
    P Selection.TickLabels.NumberFormat
    ActiveChart.Axes(xlValue).MajorGridlines.Select: Er
    Selection.Format.Line.Visible = msoFalse: Er
    P ActiveChart.Axes(xlValue).HasMajorGridlines
    P ActiveChart.Axes(xlValue).MajorGridlines.Format.Line.Visible
    ActiveChart.SetElement (msoElementLegendRight): Er
    ActiveChart.Legend.Select: Er
    P TypeName(Selection)
    ActiveChart.SetElement (msoElementPrimaryValueAxisTitleRotated): Er
    P ActiveChart.Axes(xlValue).AxisTitle.Text
    ActiveChart.Axes(xlValue, xlPrimary).AxisTitle.Text = "Pieces": Er
    P ActiveChart.Axes(xlValue).AxisTitle.Text
    ActiveChart.ChartArea.Select: Er
    With Selection.Format.Fill
        .Visible = msoTrue
        .ForeColor.ObjectThemeColor = msoThemeColorBackground1
        .ForeColor.TintAndShade = 0
        .ForeColor.Brightness = -5.0000000745058E-02
        .Transparency = 0
        .Solid
    End With: Er
    P ActiveChart.ChartArea.Interior.Color
    P ActiveChart.ChartArea.Format.Fill.ForeColor.Brightness
    ActiveSheet.Shapes(1).ScaleWidth 1.2, msoFalse, msoScaleFromTopLeft: Er
    P Round(ActiveSheet.Shapes(1).Width)
    ActiveSheet.Shapes(1).IncrementLeft 30: Er
    ActiveChart.ChartType = xlColumnClustered: Er
    P ActiveChart.ChartType
    ActiveChart.PlotBy = xlRows: Er
    P ActiveChart.SeriesCollection.Count
    ActiveChart.ClearToMatchStyle: Er
    ActiveChart.ChartStyle = 209: Er
    P ActiveChart.ChartStyle
    ActiveChart.ChartColor = 13: Er
    P ActiveChart.ChartColor
    ActiveChart.Parent.Delete: Er
    P ActiveSheet.ChartObjects.Count
    Dressed = Done()
End Function

' Formats of tick labels: of a variable, of what is selected, of an object.
Function TickFormats() As String
    Dim ws As Worksheet, c As Chart, x As Axis, o As Object, k As Variant
    On Error Resume Next
    Told(ws).Select
    ActiveSheet.Shapes.AddChart2(201, xlColumnClustered).Select
    Set c = ActiveChart
    c.SetSourceData Source:=ws.Range("A1:D5")
    Set x = c.Axes(xlValue): Set o = x
    For Each k In Array("0.00", "0,00", "#,##0", "#.##0", "#,##0.00", "#.##0,00", "#.##0 ""T""", "General", "Standard", "[Rot]0", "0%")
        x.TickLabels.NumberFormat = "0": Er
        x.TickLabels.NumberFormat = k: Er
        Ps k, x.TickLabels.NumberFormat, x.TickLabels.NumberFormatLocal, o.TickLabels.NumberFormat, o.TickLabels.NumberFormatLocal: Er
        c.Axes(xlValue).Select
        Selection.TickLabels.NumberFormat = "0": Er
        Selection.TickLabels.NumberFormat = k: Er
        Ps k, x.TickLabels.NumberFormat, x.TickLabels.NumberFormatLocal, Selection.TickLabels.NumberFormat, Selection.TickLabels.NumberFormatLocal: Er
        x.TickLabels.NumberFormatLocal = "0": Er
        x.TickLabels.NumberFormatLocal = k: Er
        Ps k, x.TickLabels.NumberFormat, x.TickLabels.NumberFormatLocal: Er
    Next
    TickFormats = Done()
End Function
