' Each in a workbook of its own
' Series of one chart that are of several kinds: which ones go together, where each goes, what becomes of the axes, the groups and their settings.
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

' Adds the number of the error there is to the line.
Private Sub E()
    said = said & " E" & Err.Number
    Err.Clear
End Sub

Private Sub NewLine(n As String)
    If said <> "" Then T said
    said = n
End Sub

Private Function Said_() As String
    NewLine ""
    Said_ = Done()
End Function

' Adds the kind and the axes of each series and which axes there are.
Private Sub Tell(c As Chart)
    Dim i As Long, g As Long, a As Long
    On Error Resume Next
    For i = 1 To c.SeriesCollection.Count: said = said & " " & c.SeriesCollection(i).ChartType & "/" & c.SeriesCollection(i).AxisGroup: Next
    said = said & " g" & c.ChartGroups.Count & " a"
    For g = 1 To 2: For a = 1 To 2: said = said & IIf(c.HasAxis(a, g), 1, 0): Next: Next
    Err.Clear
End Sub

' The same with the groups and the looks of the axes.
Private Sub State(c As Chart)
    Dim a As Long, g As Long
    On Error Resume Next
    said = said & " all " & c.ChartType: Err.Clear
    Tell c
    said = said & " |"
    For g = 1 To c.ChartGroups.Count
        With c.ChartGroups(g)
            said = said & " " & .SeriesCollection.Count & ":" & .AxisGroup & ":" & .Type & ":" & .SubType & ":" & .SeriesCollection(1).ChartType
        End With
        If Err.Number <> 0 Then E
    Next
    said = said & " |"
    For g = 1 To 2: For a = 1 To 2
        Err.Clear
        said = said & " " & a & g & "="
        said = said & c.Axes(a, g).Crosses & "," & c.Axes(a, g).MajorTickMark & "," & CLng(c.Axes(a, g).HasMajorGridlines)
        If Err.Number <> 0 Then E
    Next: Next
    Err.Clear
End Sub

' What becomes of the chart of a kind when single series are given kinds (k) or axes (g).
Private Sub Steps(ParamArray lists() As Variant)
    Dim s As Variant, p As Variant, q As Variant, c As Chart
    On Error Resume Next
    For Each s In lists
        p = Split(s, ":")
        Set c = Made(CLng(p(0))): Err.Clear
        NewLine CStr(s)
        For Each q In Split(p(1), ",")
            If Mid(q, 2, 1) = "k" Then c.SeriesCollection(CLng(Left(q, 1))).ChartType = CLng(Mid(q, 3)) Else c.SeriesCollection(CLng(Left(q, 1))).AxisGroup = CLng(Mid(q, 3))
            E
        Next
        State c
        c.Parent.Delete
    Next
End Sub

' One series of a chart of each kind of the first list becomes one of each of the second.
Private Sub Pairs(firsts As Variant)
    Dim a As Variant, b As Variant, c As Chart
    On Error Resume Next
    For Each a In firsts
        For Each b In Array(51, 52, 57, 58, 4, 63, 1, 76, 5, 69, 68, -4120, 80, -4151, 82, -4169, 74, 15, 54, -4100, -4101, 88, 83)
            If a <> b Then
                Set c = Made(CLng(a)): Err.Clear
                c.SeriesCollection(3).ChartType = b
                NewLine a & "+" & b: E
                Tell c
                c.Parent.Delete
            End If
        Next
    Next
End Sub

Public Function PairsOfBarsAndLines() As String
    Pairs Array(51, 57, 4, 1)
    PairsOfBarsAndLines = Said_()
End Function

Public Function PairsOfPiesAndNets() As String
    Pairs Array(5, -4120, -4151, 82)
    PairsOfPiesAndNets = Said_()
End Function

Public Function PairsOfPointsAndPrices() As String
    Pairs Array(-4169, 15, 54, 88)
    PairsOfPointsAndPrices = Said_()
End Function

Public Function StepsAmongBars() As String
    Steps "51:3k-4120,2k5", "51:3k5,2k-4120", "51:2k4,3k5", "51:3k5,2k4", "51:3k5,2k-4151", "51:3k-4151,2k5", "51:3k-4151,2k82", "51:3k5,2k4,1k5", "51:1k5,2k5,3k5", _
        "51:3k-4151,3k51", "51:3k5,3k51", "51:3k1,2k4,3k5", "4:3k5,3k4", "51:3k57,3k51", "51:3k-4169,3k51", "51:3k5,3k1", "51:3k5,3k57", _
        "51:2g2,3k5", "51:2g2,3k-4151", "51:2g2,2k5", "51:2g2,2k-4151", "51:3k5,3g1", "51:3k-4151,3g1", "51:3g2,3k4,3g1"
    StepsAmongBars = Said_()
End Function

Public Function StepsAmongPies() As String
    Steps "5:3k51,2k51", "5:3k51,2k4", "5:3k51,2k51,1k51", "5:3k69,2k69", "5:3k69,2k-4120", "5:3k69,3k5", "5:3k-4120,3k5", "5:3k51,3k5", "5:3k68,3k71", "5:3k51,3g1", "5:3g2", "-4120:3g2", "5:3g2,3g1", "5:3k51,2g2", _
        "5:3k4,2k4,1k4", "5:3k-4169,2k-4169,1k-4169", "5:3k1,2k1,1k1", "5:3k57,2k57,1k57", "5:3k-4151,2k-4151,1k-4151", "5:3k88,2k88,1k88", "-4120:3k51,2k51,1k51", "5:3k51,2k4,1k4", _
        "5:3k51,2k51,1k-4151", "5:3k51,2k51,1k-4120", "68:3k51,2k51,1k51", "5:3k51,2k51,1k51,2g1,3g1", "5:3k51,2k51,1k51,1g2", "5:3k51,2k51,1k51,2g1", "5:3k51,2k51,1k4,2g1,3g1", _
        "5:3k-4151,2k-4151,1k-4151,2g1,3g1", "5:3k51,2k51,1k51,1k5", "5:3k51,2k51,1k51,2k5"
    StepsAmongPies = Said_()
End Function

Public Function StepsAmongNets() As String
    Steps "-4151:3k51,2k51,1k51", "-4151:3k51,3k-4151", "-4151:3g2", "-4151:3k4,2k4,1k4", "-4151:3k-4169,2k-4169,1k-4169", "-4151:3k51,2k51,1k5", "15:3k87", "87:2k15", "15:1k87", "15:3k87,2k87,1k87", _
        "-4169:3k51", "-4169:3k51,3g2", "-4169:3g2,3k51", "51:3k-4169,2k-4169", "51:3k-4169,2k-4169,3g2", "51:3g2,3k-4169,3g1", "4:3k-4169,3g2,3g1"
    StepsAmongNets = Said_()
End Function

Public Function KindsOfGroups() As String
    Dim c As Chart, k As Variant, g As Long
    On Error Resume Next
    For Each k In Array(51, 57, 4, 65, 5, 69, 68, 71, -4120, 80, 1, 76, -4169, 72, 75, 15, 87, -4151, 81, 82, 88, 89, 90, 91, -4100, 60, -4101, -4102, 70, -4098, 83, 85, _
        52, 53, 54, 55, 56, 58, 59, 61, 62, 63, 64, 66, 67, 77, 78, 79, 73, 74, 84, 86)
        Set c = Made(51): Err.Clear
        c.ChartType = k
        NewLine CStr(k): E
        said = said & " " & c.ChartType & ":"
        For g = 1 To c.ChartGroups.Count
            said = said & " " & c.ChartGroups(g).Type & "/" & c.ChartGroups(g).SubType & "/" & c.ChartGroups(g).AxisGroup
            If Err.Number <> 0 Then E
        Next
        said = said & " s"
        For g = 1 To c.SeriesCollection.Count
            said = said & " " & c.SeriesCollection(g).Type & "/" & c.SeriesCollection(g).ChartType
            If Err.Number <> 0 Then E
        Next
        c.Parent.Delete
    Next
    KindsOfGroups = Said_()
End Function

Public Function LooksThatMakeKinds() As String
    Dim c As Chart, k As Variant
    On Error Resume Next
    For Each k In Array(5, 69, -4120, 80)
        Set c = Made(CLng(k)): Err.Clear
        c.SeriesCollection(2).Explosion = 10: NewLine k & " explosion 2": E: Tell c
        c.SeriesCollection(2).Points(1).Explosion = 0: NewLine k & " point 0": E: Tell c
        c.SeriesCollection(1).Explosion = 0: c.SeriesCollection(2).Explosion = 0: c.SeriesCollection(3).Explosion = 0: NewLine k & " all 0": E: Tell c
        c.SeriesCollection(1).Points(2).Explosion = 20: NewLine k & " point 20": E: Tell c
        c.Parent.Delete
    Next
    For Each k In Array(4, 65, 63, 66, -4151, 81, 82, -4169, 74, 75, 72, 73)
        Set c = Made(CLng(k)): Err.Clear
        NewLine k & " fresh": E: Tell c
        c.SeriesCollection(2).MarkerStyle = -4142: NewLine k & " no sign": E: Tell c
        c.SeriesCollection(2).MarkerStyle = 8: NewLine k & " circle": E: Tell c
        c.SeriesCollection(2).Format.Line.Visible = False: NewLine k & " no line": E: Tell c
        c.SeriesCollection(2).Smooth = True: NewLine k & " smooth": E: Tell c
        c.SeriesCollection(2).Format.Line.Visible = True: NewLine k & " line": E: Tell c
        c.Parent.Delete
    Next
    LooksThatMakeKinds = Said_()
End Function

Public Function GapsOfPlaces() As String
    Dim c As Chart, i As Long
    On Error Resume Next
    For i = 1 To 6
        Set c = Made(51): Err.Clear
        c.ChartGroups(1).GapWidth = 50: c.ChartGroups(1).Overlap = 10
        c.SeriesCollection(3).AxisGroup = 2
        NewLine CStr(i): E
        c.ChartGroups(2).GapWidth = 120: c.ChartGroups(2).Overlap = 20
        c.Axes(2, 1).MinimumScale = -3: c.Axes(2, 2).MinimumScale = -7
        State c
        Select Case i
            Case 1: c.SeriesCollection(2).AxisGroup = 2
            Case 2: c.SeriesCollection(3).AxisGroup = 1
            Case 3: c.SeriesCollection(2).AxisGroup = 2: E: State c: c.SeriesCollection(1).AxisGroup = 2
            Case 4: c.SeriesCollection(2).AxisGroup = 2: E: c.SeriesCollection(2).AxisGroup = 1
            Case 5: c.SeriesCollection(3).ChartType = 4: E: c.SeriesCollection(3).AxisGroup = 1
            Case 6: c.ChartGroups(1).SeriesCollection(1).AxisGroup = 2: E: c.ChartGroups(1).SeriesCollection(1).AxisGroup = 2
        End Select
        E: NewLine i & " after": State c
        said = said & " min " & c.Axes(2, 1).MinimumScale & " gaps " & c.ChartGroups(1).GapWidth & "/" & c.ChartGroups(1).Overlap
        said = said & " " & c.ChartGroups(2).GapWidth & "/" & c.ChartGroups(2).Overlap: E
        c.Parent.Delete
    Next
    GapsOfPlaces = Said_()
End Function

Public Function OneSeriesOrAll() As String
    Dim c As Chart, k As Variant, n As Long
    On Error Resume Next
    For Each k In Array(51, 4, 5, -4169, -4151, 1)
        Set c = Made(CLng(k))
        c.SeriesCollection(3).Delete: c.SeriesCollection(2).Delete: Err.Clear
        c.SeriesCollection(1).AxisGroup = 2
        NewLine k & " one": E: State c
        c.ChartGroups(1).AxisGroup = 2: E
        c.Parent.Delete
        Set c = Made(CLng(k)): Err.Clear
        c.ChartGroups(1).AxisGroup = 2
        NewLine k & " all": E: State c
        c.Parent.Delete
    Next
    For Each k In Array(88, 89, 90, 91)
        For n = 1 To 5
            Set c = Made(51)
            If n < 3 Then c.SeriesCollection(3).Delete
            If n < 2 Then c.SeriesCollection(2).Delete
            If n > 3 Then c.SeriesCollection.NewSeries.Values = "=" & c.Parent.Parent.Name & "!$B$2:$B$6"
            If n > 4 Then c.SeriesCollection.NewSeries.Values = "=" & c.Parent.Parent.Name & "!$C$2:$C$6"
            Err.Clear
            c.ChartType = k
            NewLine k & " of " & c.SeriesCollection.Count: E
            c.Parent.Delete
        Next
    Next
    OneSeriesOrAll = Said_()
End Function

Public Function PlacesOfThePlot() As String
    Dim c As Chart, s As Variant, p As Variant
    On Error Resume Next
    For Each s In Array("51:5", "51:-4120", "51:-4151", "51:82", "57:5", "4:5", "1:5", "-4169:5", "-4151:51", "5:-4120", "5:51", "51:-4169", "4:-4169")
        p = Split(s, ":")
        Set c = Made(CLng(p(0)))
        c.SeriesCollection(3).ChartType = CLng(p(1))
        c.HasTitle = True: c.HasTitle = False: Err.Clear
        c.Refresh
        NewLine CStr(s)
        With c.PlotArea
            said = said & " " & Round(.Left) & " " & Round(.Top) & " " & Round(.Width) & " " & Round(.Height) & " in " & Round(.InsideLeft) & " " & Round(.InsideTop) & " " & Round(.InsideWidth) & " " & Round(.InsideHeight)
        End With
        E
        c.HasLegend = False: c.Refresh
        With c.PlotArea
            said = said & " bare " & Round(.InsideLeft) & " " & Round(.InsideTop) & " " & Round(.InsideWidth) & " " & Round(.InsideHeight)
        End With
        c.Parent.Delete
    Next
    PlacesOfThePlot = Said_()
End Function
