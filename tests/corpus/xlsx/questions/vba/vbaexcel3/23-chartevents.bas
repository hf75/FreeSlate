' The events of a chart: which come for what macros do with its data, its looks and its parts.
'== Listener class
Option Explicit
Public WithEvents c As Chart
Public N As String
Private Sub c_Activate()
    Tells N & " Activate"
End Sub
Private Sub c_Deactivate()
    Tells N & " Deactivate"
End Sub
Private Sub c_Resize()
    Tells N & " Resize"
End Sub
Private Sub c_BeforeRightClick(Cancel As Boolean)
    Tells N & " BeforeRightClick"
End Sub
Private Sub c_BeforeDoubleClick(ByVal ElementID As Long, ByVal Arg1 As Long, ByVal Arg2 As Long, Cancel As Boolean)
    Tells N & " BeforeDoubleClick " & ElementID & " " & Arg1 & " " & Arg2
End Sub
Private Sub c_Select(ByVal ElementID As Long, ByVal Arg1 As Long, ByVal Arg2 As Long)
    Tells N & " Select " & ElementID & " " & Arg1 & " " & Arg2
End Sub
Private Sub c_SeriesChange(ByVal SeriesIndex As Long, ByVal PointIndex As Long)
    Tells N & " SeriesChange " & SeriesIndex & " " & PointIndex
End Sub
Private Sub c_Calculate()
    Tells N & " Calculate"
End Sub
'== Questions
Option Explicit
Public Out As String
Public Sub Tells(s As String)
    Out = Out & " [" & s & "]"
End Sub
Private Sub St(s As String)
    If Err.Number <> 0 Then Out = Out & " E" & Err.Number: Err.Clear
    Out = Out & vbLf & s & ":"
End Sub
Private Sub Steps(b As Workbook, s As Worksheet, ch As Chart, Optional o As ChartObject)
    On Error Resume Next
    St "value": s.Range("B2").Value = 8: DoEvents
    St "same value": s.Range("B2").Value = 8: DoEvents
    St "other cell": s.Range("H2").Value = 8: DoEvents
    St "formula": s.Range("B3").Formula = "=B2*2": DoEvents
    St "through formula": s.Range("B2").Value = 5: DoEvents
    St "kind": ch.ChartType = xlLine: DoEvents
    St "title": ch.HasTitle = True: ch.ChartTitle.Text = "T": DoEvents
    St "refresh": ch.Refresh: DoEvents
    St "source": ch.SetSourceData s.Range("A1:C4"): DoEvents
    St "values": ch.SeriesCollection(1).Values = Array(1, 2, 3): DoEvents
    If Not o Is Nothing Then
        St "width": o.Width = 300: DoEvents
        St "left": o.Left = 200: DoEvents
        St "activate": o.Activate: DoEvents
    Else
        St "activate": ch.Activate: DoEvents
    End If
    St "again": ch.Activate: DoEvents
    St "area": ch.ChartArea.Select: DoEvents
    St "plot": ch.PlotArea.Select: DoEvents
    St "plot again": ch.PlotArea.Select: DoEvents
    St "series": ch.SeriesCollection(2).Select: DoEvents
    St "point": ch.SeriesCollection(2).Points(3).Select: DoEvents
    St "title": ch.ChartTitle.Select: DoEvents
    St "legend": ch.Legend.Select: DoEvents
    St "entry": ch.Legend.LegendEntries(1).Select: DoEvents
    St "axis": ch.Axes(xlValue).Select: DoEvents
    St "gridlines": ch.Axes(xlValue).MajorGridlines.Select: DoEvents
    St "labels": ch.SeriesCollection(1).HasDataLabels = True: ch.SeriesCollection(1).DataLabels.Select: DoEvents
    St "label": ch.SeriesCollection(1).Points(2).DataLabel.Select: DoEvents
    St "deselect": ch.Deselect: DoEvents: Out = Out & " " & TypeName(Selection) & " " & (ActiveChart Is Nothing)
    St "calculate": Application.Calculate: DoEvents
    St "leave": s.Activate: s.Range("A1").Select: DoEvents
    St "end"
End Sub
Public Function Events_() As String
    Events_ = Both
End Function

Public Function Events_Seen() As String
    Application.Visible = True
    Events_Seen = Both
    Application.Visible = False
End Function

Private Function Both() As String
    Dim b As Workbook, s As Worksheet, o As ChartObject, ch As Chart, l1 As New Listener, l2 As New Listener
    Set b = Workbooks.Add
    Set s = b.Worksheets(1)
    s.Range("A1:C4").Value = 3: s.Range("B1").Value = "x": s.Range("C1").Value = "y": s.Range("A2:A4").Value = "n"
    Set o = s.ChartObjects.Add(100, 100, 250, 150)
    o.Chart.ChartType = xlColumnClustered: o.Chart.SetSourceData s.Range("A1:C4")
    Set l1.c = o.Chart: l1.N = "in"
    Out = "": Steps b, s, o.Chart, o
    Set l1.c = Nothing
    Set ch = b.Charts.Add: ch.ChartType = xlColumnClustered: ch.SetSourceData s.Range("A1:C4")
    s.Activate
    Set l2.c = ch: l2.N = "sheet"
    Out = Out & vbLf & "----"
    Steps b, s, ch
    b.Close False
    Both = Out
End Function

Private Sub Try(o As ChartObject, s As Worksheet, i As Long)
    Dim ch As Chart, x As Variant
    Set ch = o.Chart
    Select Case i
        Case 0: Named "same kind": ch.ChartType = ch.ChartType
        Case 1: Named "PlotBy": ch.PlotBy = xlRows
        Case 2: Named "same PlotBy": ch.PlotBy = ch.PlotBy
        Case 3: Named "source by": ch.SetSourceData s.Range("A1:C4"), xlColumns
        Case 4: Named "same source": ch.SetSourceData s.Range("A1:C4")
        Case 5: Named "NewSeries": ch.SeriesCollection.NewSeries
        Case 6: Named "Add": ch.SeriesCollection.Add s.Range("D1:D4")
        Case 7: Named "Extend": ch.SeriesCollection.Extend s.Range("A5:C5")
        Case 8: Named "Delete": ch.SeriesCollection(1).Delete
        Case 9: Named "Name": ch.SeriesCollection(1).Name = "New"
        Case 10: Named "XValues": ch.SeriesCollection(1).XValues = s.Range("B2:B4")
        Case 11: Named "Values": ch.SeriesCollection(1).Values = s.Range("B2:B4")
        Case 12: Named "Formula": ch.SeriesCollection(1).Formula = Replace(ch.SeriesCollection(1).Formula, "$4", "$3")
        Case 13: Named "AxisGroup": ch.SeriesCollection(1).AxisGroup = 2
        Case 14: Named "series kind": ch.SeriesCollection(1).ChartType = xlLine
        Case 15: Named "HasLegend": ch.HasLegend = Not ch.HasLegend
        Case 16: Named "HasTitle": ch.HasTitle = Not ch.HasTitle
        Case 17: Named "HasAxis": ch.HasAxis(xlValue) = False
        Case 18: Named "MinimumScale": ch.Axes(xlValue).MinimumScale = 1
        Case 19: Named "CategoryType": ch.Axes(xlCategory).CategoryType = xlCategoryScale
        Case 20: Named "ApplyLayout": ch.ApplyLayout 3
        Case 21: Named "ChartStyle": ch.ChartStyle = 5
        Case 22: Named "HasDataTable": ch.HasDataTable = True
        Case 23: Named "GapWidth": ch.ChartGroups(1).GapWidth = 50
        Case 24: Named "DisplayBlanksAs": ch.DisplayBlanksAs = xlZero
        Case 25: Named "PlotVisibleOnly": ch.PlotVisibleOnly = False
        Case 26: Named "ApplyDataLabels": ch.ApplyDataLabels
        Case 27: Named "Trendlines": ch.SeriesCollection(1).Trendlines.Add
        Case 28: Named "ErrorBar": ch.SeriesCollection(1).ErrorBar xlY, xlBoth, xlFixedValue, 1
        Case 29: Named "ClearToMatchStyle": ch.ClearToMatchStyle
        Case 30: Named "ChartWizard": ch.ChartWizard s.Range("A1:B4"), xlLine
        Case 31: Named "same width": o.Width = o.Width
        Case 32: Named "height": o.Height = 200
        Case 33: Named "shape": s.Shapes(o.Name).Width = 222
        Case 34: Named "scale": s.Shapes(o.Name).ScaleHeight 2, msoFalse
        Case 35: Named "top": o.Top = 5
        Case 36: Named "area": ch.ChartArea.Width = 199
        Case 37: Named "column": s.Columns(3).ColumnWidth = 30
        Case 38: Named "format": ch.ChartArea.Format.Fill.ForeColor.RGB = vbRed
        Case 39: Named "Type": ch.Type = xlArea
        Case 40: Named "row hidden": s.Rows(3).Hidden = True
        Case 41: Named "PlotOrder": ch.SeriesCollection(1).PlotOrder = 2
        Case 42: Named "chart color": ch.ChartColor = 11
        Case 43: Named "AutoFormat": ch.AutoFormat xlLine, 1
        Case 44: Named "FullSeriesCollection": ch.FullSeriesCollection(1).IsFiltered = True
        Case 45: Named "ChartObjects": s.ChartObjects.Width = 333
        Case 46: Named "both": o.Width = 100: o.Height = 100
        Case 47: Named "name": o.Name = "Other"
        Case 48: Named "rename sheet": s.Name = "Renamed"
        Case 49: Named "delete column": s.Columns(3).Delete
        Case 50: Named "move": ch.Location xlLocationAsObject, s.Name
        Case 51: Named "chart gone": o.Delete
    End Select
End Sub

Private Sub Named(s As String)
    Out = Out & vbLf & s & ":"
End Sub

' What of all a macro does to a chart makes it draw other data or another size.
Public Function Which_Ones() As String
    Dim b As Workbook, s As Worksheet, o As ChartObject, l As Listener, i As Long
    Out = ""
    For i = 0 To 51
        If i Mod 13 = 0 Then
            If i > 0 Then b.Close False
            Set b = Workbooks.Add
        End If
        Set s = b.Worksheets.Add
        s.Range("A1:C4").Value = 3: s.Range("B1").Value = "x": s.Range("C1").Value = "y": s.Range("A2:A4").Value = "n": s.Range("D2:D4").Value = 5
        Set o = s.ChartObjects.Add(100, 100, 250, 150)
        o.Chart.ChartType = xlColumnClustered: o.Chart.SetSourceData s.Range("A1:C4")
        Set l = New Listener: Set l.c = o.Chart: l.N = "c"
        On Error Resume Next
        Try o, s, i: DoEvents
        If Err.Number <> 0 Then Out = Out & " E" & Err.Number: Err.Clear
        On Error GoTo 0
        Set l.c = Nothing
    Next
    b.Close False
    Which_Ones = Out
End Function

Private Sub Then_(s As String)
    DoEvents
    If Err.Number <> 0 Then Out = Out & " E" & Err.Number: Err.Clear
    Out = Out & " " & TypeName(Selection) & " " & IIf(ActiveChart Is Nothing, "-", "active")
End Sub

' How a chart among cells becomes the active one and is left again.
Public Function Coming_And_Going() As String
    Dim b As Workbook, other As Workbook, s As Worksheet, o1 As ChartObject, o2 As ChartObject, l1 As New Listener, l2 As New Listener
    On Error Resume Next
    Out = ""
    Set b = Workbooks.Add
    Set s = b.Worksheets.Add
    s.Range("A1:C4").Value = 3: s.Range("B1").Value = "x": s.Range("C1").Value = "y": s.Range("A2:A4").Value = "n"
    Set o1 = s.ChartObjects.Add(100, 100, 250, 150): o1.Chart.SetSourceData s.Range("A1:C4")
    Set o2 = s.ChartObjects.Add(400, 100, 250, 150): o2.Chart.SetSourceData s.Range("A1:C4")
    s.Range("A1").Select
    Set l1.c = o1.Chart: l1.N = "1": Set l2.c = o2.Chart: l2.N = "2"
    Named "frame": o1.Select: Then_ ""
    Named "plot": o1.Chart.PlotArea.Select: Then_ ""
    Named "cell": s.Range("B2").Select: Then_ ""
    Named "same cell": s.Range("B2").Select: Then_ ""
    Named "activate": o1.Activate: Then_ ""
    Named "activate again": o1.Activate: Then_ ""
    Named "frame of it": o1.Select: Then_ ""
    Named "the other": o2.Activate: Then_ ""
    Named "shape": s.Shapes(o1.Name).Select: Then_ ""
    Named "both": s.ChartObjects.Select: Then_ ""
    Named "one": o2.Select: Then_ ""
    Named "more": o1.Select False: Then_ ""
    Named "same cell after": s.Range("B2").Select: Then_ ""
    Named "in again": o1.Activate: Then_ ""
    Named "other sheet": b.Worksheets(2).Activate: Then_ ""
    Named "back": s.Activate: Then_ ""
    Named "in once more": o1.Activate: Then_ ""
    Named "new workbook": Set other = Workbooks.Add: Then_ ""
    Named "back to it": b.Activate: Then_ ""
    Named "closed": other.Close False: Then_ ""
    Named "in for the last time": o1.Activate: Then_ ""
    Named "gone": o1.Delete: Then_ ""
    b.Close False
    Coming_And_Going = Out
End Function
