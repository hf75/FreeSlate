' Each in a workbook of its own
' Beside it: print/k-bins.xlsx, print/k-boxes.xlsx, print/k-shares.xlsx, print/k-steps.xlsx
' Pieces of charts that are not there, their labels, what is not known, and the settings of the kinds of 2016.
Private said As String

Private Function Made(ByVal kind As Long) As Chart
    Dim ws As Worksheet, r As Long, j As Long
    Set ws = ActiveWorkbook.Worksheets(1)
    ws.Range("B1").Value = "North": ws.Range("C1").Value = "South": ws.Range("D1").Value = "West"
    For r = 2 To 6
        ws.Cells(r, 1).Value = "Q" & (r - 1)
        For j = 2 To 4: ws.Cells(r, j).Value = (r * 7) Mod 5 + 1 + j: Next
    Next
    Set Made = ws.ChartObjects.Add(10, 10, 360, 240).Chart
    Made.SetSourceData ws.Range("A1:D6"), 2
    Made.ChartType = kind
End Function

' Adds a word and a value, or the number of the error there is, to the line.
Private Sub V(n As String, x As Variant)
    If Err.Number <> 0 Then said = said & " " & n & " E" & Err.Number Else said = said & " " & n & " " & x
    Err.Clear
End Sub

Private Sub E(n As String)
    said = said & " " & n & " " & Err.Number
    Err.Clear
End Sub

' Ends the line and begins the next.
Private Sub NewLine(n As String)
    If said <> "" Then T said
    said = n
End Sub

Private Function Said_() As String
    NewLine ""
    Said_ = Done()
End Function

Private Sub OfAxis(n As String, a As Axis)
    Dim x As Variant
    On Error Resume Next
    NewLine n
    If a Is Nothing Then said = said & " nothing": Exit Sub
    x = a.Type: E "type"
    x = a.AxisGroup: E "group"
    x = a.HasTitle: E "title"
    x = a.HasMajorGridlines: E "grid"
    x = a.MinimumScale: E "least"
    x = a.TickLabelPosition: E "labels"
    x = a.Border.Color: E "color"
    Set x = a.TickLabels: E "ticks"
    x = a.TickLabels.Font.Size: E "size"
    a.HasTitle = True: E "set"
    x = a.AxisTitle.Text: E "text"
End Sub

Public Function AxesNotThere() As String
    Dim c As Chart, a As Axis, k As Variant, i As Long, g As Long
    On Error Resume Next
    For Each k In Array(51, 5, -4151, -4169, 54)
        Set c = Made(CLng(k)): Err.Clear
        For i = 1 To 3
            For g = 1 To 2
                NewLine k & ""
                Set a = Nothing: Set a = c.Axes(i, g): E "get"
                OfAxis k & " axis " & i & " " & g, a
            Next
        Next
        NewLine k & ""
        Set a = Nothing: Set a = c.Axes(4): E "get 4"
        c.HasAxis(1) = False: E "off"
        Set a = Nothing: Set a = c.Axes(1): E "get"
        OfAxis k & " axis 1 off", a
        V "has", c.HasAxis(1)
        V "count", c.Axes.Count
        c.Parent.Delete
    Next
    AxesNotThere = Said_()
End Function

Public Function LinesNotThere() As String
    Dim c As Chart, a As Axis, g As Object, k As Variant, x As Variant, s As Series
    On Error Resume Next
    For Each k In Array(51, 5)
        Set c = Made(CLng(k)): Err.Clear
        If k = 51 Then
            NewLine "grid"
            Set a = c.Axes(2): a.HasMajorGridlines = False: Err.Clear
            Set g = a.MajorGridlines
            x = "": x = g.Border.Color: V "color", x
            x = "": x = g.Border.LineStyle: V "line", x
            x = "": x = g.Border.Weight: V "weight", x
            x = "": x = g.Format.Line.Visible: V "visible", x
            x = "": x = g.Format.Line.ForeColor.RGB: V "fore", x
            g.Border.Color = 255: V "set", ""
            V "has", a.HasMajorGridlines
            x = "": x = g.Border.Color: V "color", x
            a.HasMajorGridlines = True: x = "": x = g.Border.Color: V "color", x
            NewLine "minor"
            Set g = a.MinorGridlines
            x = "": x = g.Border.Color: V "color", x
            g.Format.Line.ForeColor.RGB = 255: V "set", ""
            V "has", a.HasMinorGridlines
            g.Delete: V "delete", ""
            V "has", a.HasMinorGridlines
        End If
        NewLine k & " leaders"
        Set s = c.SeriesCollection(1)
        V "leads", s.HasLeaderLines
        Set g = s.LeaderLines
        x = "": x = g.Border.Color: V "color", x
        x = "": x = g.Border.LineStyle: V "line", x
        x = "": x = g.Border.Weight: V "weight", x
        g.Border.Color = 255: V "set", ""
        x = "": x = g.Border.Color: V "color", x
        V "leads", s.HasLeaderLines
        V "labels", s.HasDataLabels
        g.Delete: V "delete", ""
        V "leads", s.HasLeaderLines
        NewLine k & " labels"
        s.HasDataLabels = True
        V "leads", s.HasLeaderLines
        x = "": x = s.LeaderLines.Border.Color: V "color", x
        s.HasLeaderLines = True: V "set", ""
        V "leads", s.HasLeaderLines
        x = "": x = s.LeaderLines.Border.Color: V "color", x
        s.LeaderLines.Delete: V "delete", ""
        V "leads", s.HasLeaderLines
    Next
    LinesNotThere = Said_()
End Function

Public Function Alignments() As String
    Dim c As Chart, k As Variant, o As Object, x As Variant, m As Variant, i As Long
    On Error Resume Next
    Set c = Made(51): c.HasTitle = True: c.Axes(2).HasTitle = True: c.SeriesCollection(1).HasDataLabels = True: c.Axes(1).TickLabels.Offset = 100
    Err.Clear
    For i = 1 To 4
        Select Case i
            Case 1: Set o = c.ChartTitle
            Case 2: Set o = c.Axes(2).AxisTitle
            Case 3: Set o = c.SeriesCollection(1).DataLabels
            Case 4: Set o = c.Axes(1).TickLabels
        End Select
        For Each m In Array("HorizontalAlignment", "VerticalAlignment", "ReadingOrder", "Orientation", "Alignment")
            NewLine TypeName(o) & "." & m
            For Each k In Array(-4108, -4107, -4117, -4130, -4131, -4152, -4160, 1, 5, 7, 99, -5002, -5003, -5004, 0, 45, 91)
                CallByName o, m, VbLet, CLng(k)
                If Err.Number <> 0 Then said = said & " " & k & "=E" & Err.Number: Err.Clear Else x = "": x = CallByName(o, m, VbGet): V k & "=", x
            Next
        Next
    Next
    Alignments = Said_()
End Function

Private Sub Look(n As String, o As Object)
    Dim x As Variant
    On Error Resume Next
    NewLine n & " " & TypeName(o)
    x = "": x = o.Format.Fill.Visible: V "fill", x
    x = "": x = o.Interior.Color: V "inside", x
    x = "": x = o.Interior.ColorIndex: V "index", x
    x = "": x = o.Format.Fill.ForeColor.RGB: V "fore", x
    x = "": x = o.Format.Line.Visible: V "line", x
    x = "": x = o.Border.LineStyle: V "style", x
    x = "": x = o.Font.Size: V "size", x
    x = "": x = o.NumberFormat: V "format", x
    x = "": x = o.Position: V "place", x
    x = "": x = o.ShowCategoryName: V "names", x
    x = "": x = o.Orientation: V "turn", x
    x = "": x = o.Name: V "name", x
End Sub

Public Function LabelsOfAllAndOne() As String
    Dim c As Chart, s As Series
    On Error Resume Next
    Set c = Made(51): Set s = c.SeriesCollection(1): Err.Clear
    c.HasTitle = True: c.Axes(2).HasTitle = True
    s.HasDataLabels = True
    Look "all", s.DataLabels
    Look "one", s.Points(1).DataLabel
    Look "title", c.ChartTitle
    Look "axis", c.Axes(2).AxisTitle
    s.Trendlines.Add(xlLinear).DisplayEquation = True
    Look "trend", s.Trendlines(1).DataLabel
    With s.Points(2).DataLabel
        .Font.Size = 14: .NumberFormat = "0.0": .Position = 3: .Format.Fill.ForeColor.RGB = 65535: .Orientation = 30: .ShowCategoryName = True
    End With
    s.Points(3).DataLabel.Text = "Mine"
    Err.Clear
    Look "mixed", s.DataLabels
    Look "two", s.Points(2).DataLabel
    s.DataLabels.Font.Size = 20: Look "size", s.Points(2).DataLabel
    s.DataLabels.NumberFormat = "0.000": Look "format", s.Points(2).DataLabel
    s.DataLabels.Position = -4108: Look "place", s.Points(2).DataLabel
    s.DataLabels.Format.Fill.ForeColor.RGB = 255: Look "fill", s.Points(2).DataLabel
    s.DataLabels.Orientation = 45: Look "turn", s.Points(2).DataLabel
    s.DataLabels.ShowCategoryName = False: Look "names", s.Points(2).DataLabel
    Look "own", s.Points(3).DataLabel
    V "text", s.Points(3).DataLabel.Text
    LabelsOfAllAndOne = Said_()
End Function

Private Sub Tell(s As Series, n As String)
    Dim i As Long, l As DataLabel
    On Error Resume Next
    NewLine n & " has " & s.HasDataLabels
    If Not s.HasDataLabels Then Exit Sub
    For i = 1 To s.Points.Count
        said = said & " | " & s.Points(i).HasDataLabel
        Set l = Nothing: Set l = s.Points(i).DataLabel
        If Not l Is Nothing Then
            said = said & " " & l.Text & "," & l.ShowValue & l.ShowCategoryName & l.ShowSeriesName & "," & l.Position & "," & l.Font.Size & "," & l.Font.Bold & "," & l.Font.Color & "," & l.Format.Fill.Visible & "," & l.Interior.Color & "," & l.NumberFormat & "," & l.AutoText & "," & l.Orientation & "," & l.Separator & "," & l.ShowLegendKey
        End If
        Err.Clear
    Next
End Sub

Public Function Propagated() As String
    Dim c As Chart, s As Series
    On Error Resume Next
    Set c = Made(51): Set s = c.SeriesCollection(1): Err.Clear
    s.DataLabels.Propagate 1: V "none", ""
    s.HasDataLabels = True
    With s.Points(2).DataLabel
        .Font.Size = 14: .Font.Bold = True: .Font.Color = 255: .Position = 3: .ShowCategoryName = True: .Format.Fill.ForeColor.RGB = 65535: .Orientation = 30
    End With
    Err.Clear
    Tell s, "one"
    s.DataLabels.Propagate 2: Tell s, "two"
    s.Points(3).DataLabel.Text = "Mine": Err.Clear
    s.DataLabels.Propagate 3: Tell s, "three"
    NewLine "wrong"
    s.DataLabels.Propagate 0: V "zero", ""
    s.DataLabels.Propagate 9: V "nine", ""
    s.DataLabels.Propagate -1: V "minus", ""
    s.DataLabels.Propagate "x": V "text", ""
    s.Points(4).DataLabel.Delete: Tell s, "deleted"
    s.DataLabels.Propagate 4: Tell s, "gone"
    Set s = c.SeriesCollection(3)
    s.Points(1).HasDataLabel = True: Tell s, "lone"
    s.Points(1).DataLabel.Font.Size = 16
    s.DataLabels.Propagate 1: Tell s, "spread"
    Propagated = Said_()
End Function

Public Function LabelsByNumber() As String
    Dim c As Chart, s As Series, o As Object, x As Variant
    On Error Resume Next
    Set c = Made(51): Set s = c.SeriesCollection(1): Set o = s: Err.Clear
    Set x = s.DataLabels(1): V "early", ""
    Set x = o.DataLabels(1): V "late", ""
    Set x = s.DataLabels: V "all", TypeName(x)
    Set x = s.DataLabels.Item(1): V "item", ""
    s.Points(2).HasDataLabel = True: Err.Clear
    Set x = s.DataLabels(1): V "one", ""
    Set x = s.DataLabels(2): V "two", ""
    Set x = s.DataLabels(9): V "nine", ""
    Set x = s.DataLabels(0): V "zero", ""
    V "count", s.DataLabels.Count
    LabelsByNumber = Said_()
End Function

Public Function LabelOfATrend() As String
    Dim c As Chart, l As DataLabel, m As Variant, x As Variant, u As Trendline
    On Error Resume Next
    Set c = Made(51)
    Set u = c.SeriesCollection(2).Trendlines.Add(xlLinear): u.DisplayEquation = True: Err.Clear
    Set l = u.DataLabel
    For Each m In Array("AutoText", "HorizontalAlignment", "VerticalAlignment", "Orientation", "ReadingOrder", "NumberFormat", "NumberFormatLinked", "Position", "Separator", "ShowBubbleSize", "ShowCategoryName", "ShowLegendKey", "ShowPercentage", "ShowRange", "ShowSeriesName", "ShowValue", "Type", "Name")
        x = "": x = CallByName(l, m, VbGet): V CStr(m), x
    Next
    x = "": x = l.Position: V "Position", x
    x = "": x = l.ShowValue: V "ShowValue", x
    LabelOfATrend = Said_()
End Function

Private Sub Lets(o As Object, m As String, x As Variant)
    On Error Resume Next
    CallByName o, m, VbLet, x
    E TypeName(o) & "." & m & "= by name"
End Sub

Private Sub Gets(o As Object, m As String, x As Variant)
    Dim r As Variant
    On Error Resume Next
    r = CallByName(o, m, VbGet, x)
    E TypeName(o) & "." & m & " by name"
End Sub

Private Sub Calls(o As Object, m As String, x As Variant)
    Dim r As Variant
    On Error Resume Next
    r = CallByName(o, m, VbMethod, x)
    E TypeName(o) & "." & m & " by name"
End Sub

' Errors of members bound early, late and by name.
Public Function ErrorsOfCalls() As String
    Dim ws As Worksheet, s As Shape, o As Object, x As Variant, all As Shapes, f As FillFormat, l As LineFormat, tf As TextFrame2, aj As Adjustments, r As Range
    On Error Resume Next
    Set ws = ActiveWorkbook.Worksheets(1)
    Set all = ws.Shapes
    Set s = all.AddShape(1, 10, 10, 50, 40): Err.Clear
    Set o = s
    NewLine "": Lets s, "AutoShapeType", 999: s.AutoShapeType = 999: E "early": o.AutoShapeType = 999: E "late"
    NewLine "": Calls s, "ZOrder", 99: s.ZOrder 99: E "early": o.ZOrder 99: E "late"
    NewLine "": Lets s, "Placement", 99: s.Placement = 99: E "early": o.Placement = 99: E "late"
    NewLine "": Lets s, "Width", -5: s.Width = -5: E "early": o.Width = -5: E "late"
    NewLine "": Lets s, "ShapeStyle", 999: s.ShapeStyle = 999: E "early": o.ShapeStyle = 999: E "late"
    NewLine "": Calls s, "Flip", 9: s.Flip 9: E "early": o.Flip 9: E "late"
    Set o = all
    NewLine "": Gets all, "Item", 99: Set x = all.Item(99): E "early": Set x = o.Item(99): E "late"
    NewLine "": Gets all, "Item", "none": Set x = all.Item("none"): E "early": Set x = o.Item("none"): E "late"
    NewLine "": Set x = all.AddShape(9999, 1, 1, 1, 1): E "early": Set x = o.AddShape(9999, 1, 1, 1, 1): E "late"
    Set f = s.Fill: Set o = f
    NewLine "": Lets f, "Transparency", 5: f.Transparency = 5: E "early": o.Transparency = 5: E "late"
    Set l = s.Line: Set o = l
    NewLine "": Lets l, "DashStyle", 99: l.DashStyle = 99: E "early": o.DashStyle = 99: E "late"
    NewLine "": Lets l, "Weight", -5: l.Weight = -5: E "early": o.Weight = -5: E "late"
    Set tf = s.TextFrame2: Set o = tf
    NewLine "": Lets tf, "Orientation", 99: tf.Orientation = 99: E "early": o.Orientation = 99: E "late"
    NewLine "": Lets tf, "VerticalAnchor", 99: tf.VerticalAnchor = 99: E "early": o.VerticalAnchor = 99: E "late"
    Set aj = s.Adjustments: Set o = aj
    NewLine "": Gets aj, "Item", 99: x = aj.Item(99): E "early": x = o.Item(99): E "late"
    Set r = ws.Range("A1"): Set o = r: Err.Clear
    NewLine "": Lets r, "ColumnWidth", 999: r.ColumnWidth = 999: E "early": o.ColumnWidth = 999: E "late"
    NewLine "": Calls r, "Offset", -1: Set x = r.Offset(-1): E "early": Set x = o.Offset(-1): E "late"
    Set o = Application.CommandBars: Err.Clear
    NewLine "": Gets o, "Item", "none": Set x = Application.CommandBars.Item("none"): E "early": Set x = o.Item("none"): E "late"
    Set o = ActiveWorkbook.CustomDocumentProperties: Err.Clear
    NewLine "": Gets o, "Item", "none": Set x = o.Item("none"): E "late"
    Set o = ActiveWorkbook.BuiltinDocumentProperties: Err.Clear
    NewLine "": Gets o, "Item", "none": Set x = o.Item("none"): E "late"
    Set o = ActiveWorkbook.Theme.ThemeColorScheme: Err.Clear
    NewLine "": Calls o, "Colors", 99: Set x = ActiveWorkbook.Theme.ThemeColorScheme.Colors(99): E "early": Set x = o.Colors(99): E "late"
    Set o = ws.Hyperlinks: Err.Clear
    NewLine "": Gets o, "Item", 9: Set x = ws.Hyperlinks.Item(9): E "early": Set x = o.Item(9): E "late"
    Set o = ActiveWorkbook.SlicerCaches: Err.Clear
    NewLine "": Gets o, "Item", 9: Set x = ActiveWorkbook.SlicerCaches.Item(9): E "early": Set x = o.Item(9): E "late"
    Set o = ActiveWorkbook.CustomXMLParts: Err.Clear
    NewLine "": Gets o, "Item", 99: Set x = ActiveWorkbook.CustomXMLParts.Item(99): E "early": Set x = o.Item(99): E "late"
    ErrorsOfCalls = Said_()
End Function

Private Sub Bins(g As ChartGroup)
    Dim k As Variant, x As Variant
    On Error Resume Next
    For Each k In Array("BinsType", "BinWidthValue", "BinsCountValue", "BinsOverflowEnabled", "BinsOverflowValue", "BinsUnderflowEnabled", "BinsUnderflowValue", "GapWidth")
        x = "": x = CallByName(g, k, VbGet): V CStr(k), x
    Next
End Sub

Public Function KindsOf2016() As String
    Dim w As Workbook, c As Chart, i As Long, k As Variant, x As Variant
    On Error Resume Next
    Set w = Workbooks.Open(ThisWorkbook.Path & "\k-bins.xlsx")
    For i = 1 To 4
        NewLine "bins " & i: Bins w.Worksheets("Page").ChartObjects(i).Chart.ChartGroups(1)
    Next
    w.Close False
    Set w = Workbooks.Open(ThisWorkbook.Path & "\k-shares.xlsx")
    Set c = w.Worksheets("Page").ChartObjects(1).Chart: Err.Clear
    NewLine "shares"
    For Each k In Array(0, 1, 2, 3)
        c.FullSeriesCollection(1).ParentDataLabelOption = k: E "set " & k
        x = "": x = c.FullSeriesCollection(1).ParentDataLabelOption: V "is", x
    Next
    For i = 1 To 4 Step 2
        Set c = w.Worksheets("Page").ChartObjects(i).Chart: Err.Clear
        NewLine "sorted " & i
        For Each k In Array(1, 2, 0, 5)
            c.FullSeriesCollection(1).ValueSortOrder = k: E "set " & k
            x = "": x = c.FullSeriesCollection(1).ValueSortOrder: V "is", x
        Next
    Next
    w.Close False
    Set w = Workbooks.Open(ThisWorkbook.Path & "\k-boxes.xlsx")
    Set c = w.Worksheets("Page").ChartObjects(2).Chart: Err.Clear
    NewLine "boxes"
    c.FullSeriesCollection(1).QuartileCalculationInclusiveMedian = True: E "set"
    V "one", c.FullSeriesCollection(1).QuartileCalculationInclusiveMedian
    V "two", c.FullSeriesCollection(2).QuartileCalculationInclusiveMedian
    w.Close False
    Set w = Workbooks.Open(ThisWorkbook.Path & "\k-steps.xlsx")
    Set c = w.Worksheets("Page").ChartObjects(2).Chart: Err.Clear
    NewLine "steps"
    For i = 1 To 5: V i & "", c.FullSeriesCollection(1).Points(i).IsTotal: Next
    c.FullSeriesCollection(1).Points(3).IsTotal = True: E "set"
    c.FullSeriesCollection(1).Points(5).IsTotal = False: E "set"
    For i = 1 To 5: V i & "", c.FullSeriesCollection(1).Points(i).IsTotal: Next
    w.Close False
    KindsOf2016 = Said_()
End Function

' What the kinds before say when they are asked for the settings of those.
Public Function NotOfThisKind() As String
    Dim c As Chart, s As Series, g As ChartGroup, k As Variant, x As Variant
    On Error Resume Next
    Set c = Made(51): Set s = c.SeriesCollection(1): Set g = c.ChartGroups(1): Err.Clear
    NewLine "group": Bins g
    g.BinsType = 1: E "type": g.BinWidthValue = 1: E "width": g.BinsOverflowEnabled = True: E "over"
    NewLine "series"
    For Each k In Array("ParentDataLabelOption", "QuartileCalculationInclusiveMedian", "ValueSortOrder", "GeoProjectionType", "GeoMappingLevel", "RegionLabelOption", "SeriesColorGradientStyle")
        x = "": x = CallByName(s, k, VbGet): V CStr(k), x
        CallByName s, k, VbLet, 1: E "set"
    Next
    NewLine "point"
    V "total", s.Points(1).IsTotal
    s.Points(1).IsTotal = True: E "set"
    NewLine "axis"
    For Each k In Array(1, 2)
        x = "": x = c.Axes(k).CategorySortOrder: V "sorted", x
        c.Axes(k).CategorySortOrder = 1: E "set"
    Next
    NewLine "property"
    c.SetProperty "Something", 1: E "set"
    x = "": x = c.GetProperty("Something"): V "get", x
    x = "": x = s.GetProperty("Something"): V "get", x
    NotOfThisKind = Said_()
End Function

' Which points and places the slices of round charts have.
Public Function Slices() As String
    Dim c As Chart, k As Variant, i As Variant, j As Long, x As Double, n As String
    On Error Resume Next
    For Each k In Array(5, 69, -4120, 80, 68, 71, -4102, 70, 51, 4)
        Set c = Made(CLng(k)): Err.Clear
        NewLine k & " points": V "", c.SeriesCollection(1).Points.Count
        For Each i In Array(1, 5, 6, 7)
            n = ""
            For j = 0 To 10
                x = 0: x = c.SeriesCollection(1).Points(i).PieSliceLocation(1, j)
                n = n & IIf(Err.Number = 0, "+", "-" & Err.Number): Err.Clear
            Next
            said = said & " " & i & " " & n
        Next
        c.Parent.Delete
    Next
    Slices = Said_()
End Function

' Cells that are cut out to a chart: an empty side of names counts as one line of names.
Public Function SidesOfNames() As String
    Dim ws As Worksheet, c As Chart, k As Variant, i As Long, r As Long, j As Long
    On Error Resume Next
    Set ws = ActiveWorkbook.Worksheets(1)
    For Each k In Array("both", "no corner", "no names", "no heads", "nothing")
        ws.Cells.Clear
        For r = 2 To 5: For j = 2 To 4: ws.Cells(r, j).Value = r * j: Next: Next
        If k = "both" Then ws.Range("A1").Value = "x"
        If k <> "no names" And k <> "nothing" Then ws.Range("A2:A5").Value = "n"
        If k <> "no heads" And k <> "nothing" Then ws.Range("B1:D1").Value = "h"
        Set c = ws.ChartObjects.Add(10, 10, 300, 200).Chart
        c.SetSourceData ws.Range("A1:D5"): Err.Clear
        NewLine k & ""
        For i = 1 To c.SeriesCollection.Count: V i & "", c.SeriesCollection(i).Formula: Next
        c.Parent.Delete
    Next
    SidesOfNames = Said_()
End Function
