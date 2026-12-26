' Templates of charts: what a chart takes over of one, with as many series, with more and with fewer, with titles and without, what cannot take one over, which files are templates, what lies in one.
Option Explicit

Private Function Own(f As String) As String
    Own = ThisWorkbook.Path & "\" & f
End Function

Private Function Sheet() As Worksheet
    Set Sheet = Workbooks.Add.Worksheets(1)
    Sheet.Name = "Data"
    Sheet.Range("A1:E1").Value = Array("", "North", "South", "West", "East")
    Sheet.Range("A2:E2").Value = Array("Q1", 5, 7, 3, 2)
    Sheet.Range("A3:E3").Value = Array("Q2", 8, 4, 6, 3)
    Sheet.Range("A4:E4").Value = Array("Q3", 3, 9, 5, 4)
End Function

Private Function Made(s As Worksheet, cells As String, Optional kind As Long = 51) As Chart
    Set Made = s.ChartObjects.Add(20, 90, 400, 240).Chart
    Made.ChartType = kind
    Made.SetSourceData s.Range(cells), 2
End Function

' A chart with a look of its own for all that a template keeps.
Private Function Rich(s As Worksheet) As Chart
    Set Rich = Made(s, "A1:C4")
    With Rich
        .SeriesCollection(2).ChartType = 65
        .SeriesCollection(2).AxisGroup = 2
        .SeriesCollection(2).MarkerStyle = 1: .SeriesCollection(2).MarkerSize = 9
        .SeriesCollection(1).Format.Fill.ForeColor.RGB = 4097
        .SeriesCollection(1).HasDataLabels = True
        .SeriesCollection(1).Points(2).Format.Fill.ForeColor.RGB = 77
        .ChartGroups(1).GapWidth = 40
        .HasTitle = True: .ChartTitle.Text = "Of the template": .ChartTitle.Font.Size = 21
        .Axes(2, 1).HasTitle = True: .Axes(2, 1).AxisTitle.Text = "Pieces": .Axes(2, 1).AxisTitle.Font.Bold = True
        .Axes(2, 1).MinimumScale = -2: .Axes(2, 1).TickLabels.NumberFormat = "0%"
        .Axes(1, 1).HasMajorGridlines = True
        .HasLegend = True: .Legend.Position = -4160
        .ChartArea.Format.Fill.ForeColor.RGB = 14540253
    End With
End Function

Private Sub Tell(h As Chart)
    Dim i As Long
    Q h, "ChartType", "HasTitle", "HasLegend"
    If h.HasTitle Then T "title [" & h.ChartTitle.Text & "] " & h.ChartTitle.Font.Size
    If h.HasLegend Then Q h.Legend, "Position"
    T "area " & h.ChartArea.Format.Fill.ForeColor.RGB
    For i = 1 To h.SeriesCollection.Count
        Q h.SeriesCollection(i), "Name", "Formula", "ChartType", "AxisGroup", "HasDataLabels", "PlotOrder"
        If h.SeriesCollection(i).ChartType = 65 Then Q h.SeriesCollection(i), "MarkerStyle", "MarkerSize"
        T "fill " & h.SeriesCollection(i).Format.Fill.Type & " " & (h.SeriesCollection(i).Format.Fill.ForeColor.RGB = 4097)
    Next
    For i = 1 To 2
        T "axis " & i & " " & h.HasAxis(i, 1) & " " & h.HasAxis(i, 2)
        If h.HasAxis(i, 1) Then
            Q h.Axes(i, 1), "HasTitle", "HasMajorGridlines"
            If h.Axes(i, 1).HasTitle Then T "axis title [" & h.Axes(i, 1).AxisTitle.Text & "] " & h.Axes(i, 1).AxisTitle.Font.Bold
            Q h.Axes(i, 1).TickLabels, "NumberFormat", "NumberFormatLinked"
        End If
    Next
    If h.HasAxis(2, 1) Then Q h.Axes(2, 1), "MinimumScale", "MinimumScaleIsAuto", "MaximumScaleIsAuto"
End Sub

' As many series, more, fewer, one.
Public Function Counts_() As String
    Dim s As Worksheet, h As Chart, c As Variant
    Set s = Sheet()
    Rich(s).SaveChartTemplate Own("rich")
    P Len(Dir(Own("rich.crtx"))) > 0
    For Each c In Array("A1:C4", "A1:E4", "A1:B4")
        T "of " & c
        Set h = Made(s, CStr(c))
        h.ApplyChartTemplate Own("rich.crtx")
        Tell h
        P h.ChartGroups(1).GapWidth
        P h.SeriesCollection(1).Points(2).Format.Fill.ForeColor.RGB
        P h.SeriesCollection(1).Points(3).Format.Fill.ForeColor.RGB
    Next
    s.Parent.Close False
    Counts_ = Done()
End Function

' What the chart says of itself stays: its titles, its place, its name, what it is told of the cells.
Public Function Titles_() As String
    Dim s As Worksheet, h As Chart
    Set s = Sheet()
    Rich(s).SaveChartTemplate Own("titles")
    Set h = Made(s, "A1:C4")
    h.HasTitle = True: h.ChartTitle.Text = "Its own": h.ChartTitle.Font.Size = 9
    h.Axes(2, 1).HasTitle = True: h.Axes(2, 1).AxisTitle.Text = "Own axis"
    h.Axes(1, 1).HasTitle = True: h.Axes(1, 1).AxisTitle.Text = "Quarters"
    h.Parent.Name = "Mine": h.PlotVisibleOnly = False: h.DisplayBlanksAs = 2
    h.ApplyChartTemplate Own("titles.crtx")
    Tell h
    Q h, "PlotVisibleOnly", "DisplayBlanksAs"
    Q h.Parent, "Name", "Left", "Top", "Width", "Height"
    ' One of a cell keeps to it.
    Set h = Made(s, "A1:C4")
    h.HasTitle = True: h.ChartTitle.Formula = "=Data!$B$1"
    h.ApplyChartTemplate Own("titles.crtx")
    T "[" & h.ChartTitle.Text & "] " & h.ChartTitle.Formula
    ' A template without a title.
    Set h = Made(s, "A1:C4", 5): h.HasTitle = False
    h.SaveChartTemplate Own("pie")
    Set h = Made(s, "A1:C4"): h.HasTitle = True: h.ChartTitle.Text = "Gone?"
    h.ApplyChartTemplate Own("pie.crtx")
    Tell h
    s.Parent.Close False
    Titles_ = Done()
End Function

' Other kinds under a template.
Public Function Kinds_() As String
    Dim s As Worksheet, h As Chart, c As Variant
    Set s = Sheet()
    Set h = Made(s, "A1:C4", -4169)
    h.SeriesCollection(1).MarkerStyle = 3
    h.SaveChartTemplate Own("points")
    For Each c In Array(51, 5, -4151, 76, 65)
        Set h = Made(s, "A1:D4", CLng(c))
        On Error Resume Next
        h.ApplyChartTemplate Own("points.crtx")
        T c & " E" & Err.Number: Err.Clear
        On Error GoTo 0
        T h.ChartType & " " & h.SeriesCollection.Count & " " & h.SeriesCollection(1).Formula
        T h.SeriesCollection(3).ChartType & " " & h.SeriesCollection(3).Formula
        T h.SeriesCollection(1).MarkerStyle
    Next
    s.Parent.Close False
    Kinds_ = Done()
End Function

' Which files are none, which names a file gets.
Public Function Files_() As String
    Dim s As Worksheet, h As Chart, n As Integer
    Set s = Sheet()
    Set h = Made(s, "A1:C4")
    On Error Resume Next
    h.SaveChartTemplate Own("one.txt"): T "one.txt E" & Err.Number & " " & Dir(Own("one*")): Err.Clear
    h.SaveChartTemplate Own("two.CRTX"): T "two.CRTX E" & Err.Number & " " & LCase(Dir(Own("two*"))): Err.Clear
    h.SaveChartTemplate Own("nofolder\one"): T "folder E" & Err.Number: Err.Clear
    h.ApplyChartTemplate Own("nothing.crtx"): T "missing E" & Err.Number: Err.Clear
    n = FreeFile
    Open Own("words.crtx") For Output As #n
    Print #n, "no template"
    Close #n
    h.ApplyChartTemplate Own("words.crtx"): T "words E" & Err.Number: Err.Clear
    h.ApplyChartTemplate Own("one.txt.crtx"): T "one.txt.crtx E" & Err.Number: Err.Clear
    T h.ChartType & " " & h.SeriesCollection.Count
    s.Parent.Close False
    Files_ = Done()
End Function

' A chart on a sheet of its own, and one without series.
Public Function Others_() As String
    Dim s As Worksheet, h As Chart
    Set s = Sheet()
    Rich(s).SaveChartTemplate Own("others")
    Set h = s.Parent.Charts.Add
    h.SetSourceData s.Range("A1:C4"), 2
    h.ApplyChartTemplate Own("others.crtx")
    Tell h
    Set h = s.ChartObjects.Add(20, 90, 400, 240).Chart
    On Error Resume Next
    h.ApplyChartTemplate Own("others.crtx"): T "empty E" & Err.Number: Err.Clear
    T h.SeriesCollection.Count & " " & h.HasTitle
    h.SetSourceData s.Range("A1:C4"), 2: T "data E" & Err.Number: Err.Clear
    T h.SeriesCollection.Count & " " & h.SeriesCollection(1).ChartType & " " & h.SeriesCollection(2).ChartType
    s.Parent.Close False
    Others_ = Done()
End Function
