' The galleries charts of Excel 4 and 5 were chosen from: the commands GALLERY.…, COMBINATION, CHART.WIZARD, and the members ChartWizard and AutoFormat with their formats.
Option Explicit

Private Function V(ByVal o As Object, ByVal n As String) As String
    Dim r
    On Error Resume Next
    r = CallByName(o, n, VbGet)
    If Err.Number <> 0 Then
        V = "!"
    ElseIf VarType(r) = vbBoolean Then
        V = IIf(r, "T", "F")
    Else
        V = CStr(r)
    End If
End Function

Private Function Tx(ByVal o As Object) As String
    On Error Resume Next
    Tx = Replace(Replace(CStr(o.Text), vbLf, "/"), vbCr, "/")
End Function

' The kind; lines, nets and points without their signs, which Excel does not always know a number for after these commands.
Private Function Kinds_(ByVal number As String) As String
    Select Case number
        Case "4", "65", "-4151", "81", "-4169", "72", "73", "74", "75", "!": Kinds_ = "lined"
        Case Else: Kinds_ = number
    End Select
End Function

' What a chart is like, in short.
Private Function Look(ByVal c As Chart) As String
    Dim t, i, a, s As Series, g, ax, w, l, n
    On Error Resume Next
    t = Kinds_(V(c, "ChartType"))
    w = c.HasTitle: If w And Tx(c.ChartTitle) <> "N" Then t = t & " title=" & Tx(c.ChartTitle)
    w = c.HasLegend: If w Then t = t & " legend" & V(c.Legend, "Position")
    For i = 1 To 2: For a = 1 To 3
        w = False: w = c.HasAxis(a, i)
        If w Then
            Set ax = c.Axes(a, i)
            t = t & " a" & a & i
            w = ax.HasTitle: If w Then t = t & "=" & Tx(ax.AxisTitle)
            w = ax.HasMajorGridlines: If w Then t = t & "G"
            w = ax.HasMinorGridlines: If w Then t = t & "g"
            w = False: w = (ax.ScaleType = -4133): If w Then t = t & "log"
        End If
    Next: Next
    n = 0: n = c.ChartType
    If n < 0 And n <> -4111 And n <> -4120 And n <> -4151 And n <> -4169 Or n > 53 And n < 63 Or n > 77 And n < 80 Or n = 83 Then t = t & " view" & V(c, "Elevation") & "/" & V(c, "Rotation") & "/" & V(c, "Perspective") & "/" & V(c, "RightAngleAxes") & "/" & V(c, "AutoScaling")
    For Each g In c.ChartGroups
        t = t & " |"
        n = 0: n = g.SeriesCollection(1).ChartType
        If n > 50 And n < 63 Then t = t & "gap" & V(g, "GapWidth")
        If n > 50 And n < 54 Or n > 56 And n < 60 Then t = t & " over" & V(g, "Overlap")
        If V(g, "HasDropLines") = "T" Then t = t & " drop"
        If V(g, "HasHiLoLines") = "T" Then t = t & " hilo"
        If V(g, "HasUpDownBars") = "T" Then t = t & " updown"
        If V(g, "HasSeriesLines") = "T" Then t = t & " lines"
        If n = 81 Or n = 82 Or n = -4151 Or n = 0 And c.HasAxis(1) = False Then t = t & " radar" & IIf(V(g, "HasRadarAxisLabels") = "T", "T", "F")
        If V(g, "VaryByCategories") = "T" Then t = t & " vary"
    Next
    For Each s In c.SeriesCollection
        n = 0: n = s.ChartType: If n = 0 Then n = 4
        t = t & " " & s.Name & Kinds_(CStr(n)) & IIf(s.AxisGroup = 2, "'", "")
        If n = 4 Or n = 65 Or n < -4168 Or n > 71 And n < 76 Or n > 87 And n < 92 Then t = t & " m" & IIf(s.MarkerStyle = -4142, "0", "1") & IIf(s.Border.LineStyle = -4142, " bare", "") & IIf(s.Smooth, " smooth", "")
        If s.HasDataLabels Then
            Set l = Nothing: Set l = s.DataLabels
            t = t & " L" & IIf(l.ShowSeriesName, "s", "") & IIf(l.ShowCategoryName, "c", "") & IIf(l.ShowValue, "v", "") & IIf(l.ShowPercentage, "p", "") & IIf(l.ShowLegendKey, "k", "")
        End If
        If s.HasErrorBars Then t = t & " E"
    Next
    n = 0: n = c.ChartType
    If n = 5 Or n = 69 Or n = 70 Or n = 80 Or n = -4102 Or n = -4120 Then t = t & " x" & V(c.SeriesCollection(1).Points(1), "Explosion") & "/" & V(c.SeriesCollection(1).Points(2), "Explosion")
    Look = t
    Err.Clear
End Function

Private Function Data() As Worksheet
    Dim s As Object
    For Each s In ThisWorkbook.Sheets
        If s.Name = "Data" Then Set Data = s: Exit Function
    Next
    Set s = ThisWorkbook.Worksheets.Add
    s.Name = "Data"
    With s
        .Range("A1:F1").Value = Array("", "N", "S", "W", "X", "Y")
        .Range("A2:F2").Value = Array("Q1", 3, 5, 4, 1, 5)
        .Range("A3:F3").Value = Array("Q2", 4, 2, 6, 2, 6)
        .Range("A4:F4").Value = Array("Q3", 5, 7, 5, 3, 7)
        .Range("A5:F5").Value = Array("Q4", 6, 4, 8, 4, 3)
    End With
    Set Data = s
End Function

' A chart on a sheet of its own.
Private Function Fresh_(ByVal kind As Long, Optional ByVal cells As String = "A1:D5") As Chart
    Dim c As Chart, d As Worksheet
    Set d = Data()
    Set c = ThisWorkbook.Charts.Add
    c.ChartType = kind
    c.SetSourceData d.Range(cells), 2
    c.Activate
    Set Fresh_ = c
End Function

Private Sub Drop_(ByVal c As Chart)
    Application.DisplayAlerts = False
    c.Delete
End Sub

' What commands say, one after the other, each on the chart as the one before left it.
Private Sub Say_(ByVal commands As String)
    Dim s, r
    On Error Resume Next
    For Each s In Split(commands, ";;")
        Err.Clear
        r = Empty
        r = Application.ExecuteExcel4Macro(CStr(s))
        If Err.Number <> 0 Then P "E" & Err.Number Else P r
    Next
End Sub

' A gallery of Excel 4: each number on a chart of its own.
Private Sub Gallery_(ByVal name As String, ByVal first As Long, ByVal last As Long, Optional ByVal cells As String = "A1:D5", Optional ByVal kind As Long = 51)
    Dim i As Long, c As Chart
    For i = first To last
        Set c = Fresh_(kind, cells)
        Say_ name & "(" & i & ")"
        P CStr(i) & ": " & Look(c)
        Drop_ c
    Next
End Sub

Private Sub Wizard_(ByVal kind As Long, ByVal first As Long, ByVal last As Long, Optional ByVal cells As String = "A1:D5")
    Dim i As Long, c As Chart
    For i = first To last
        Set c = Fresh_(51, cells)
        On Error Resume Next
        c.ChartWizard Gallery:=kind, Format:=i
        If Err.Number <> 0 Then P "E" & Err.Number: Err.Clear
        On Error GoTo 0
        P CStr(i) & ": " & Look(c)
        Drop_ c
    Next
End Sub

Private Sub Auto_(ByVal kind As Long, ParamArray numbers())
    Dim i, c As Chart
    For Each i In numbers
        Set c = Fresh_(51)
        On Error Resume Next
        If i < 0 Then c.AutoFormat kind Else c.AutoFormat kind, i
        If Err.Number <> 0 Then P "E" & Err.Number: Err.Clear
        On Error GoTo 0
        P CStr(i) & ": " & Look(c)
        Drop_ c
    Next
End Sub

Function GArea() As String
    Gallery_ "GALLERY.AREA", 1, 6
    GArea = Done
End Function

Function GBar() As String
    Gallery_ "GALLERY.BAR", 1, 11
    GBar = Done
End Function

Function GColumn() As String
    Gallery_ "GALLERY.COLUMN", 1, 11
    GColumn = Done
End Function

Function GColumnOne() As String
    Gallery_ "GALLERY.COLUMN", 2, 2, "A1:B5"
    GColumnOne = Done
End Function

Function GLine() As String
    Gallery_ "GALLERY.LINE", 1, 11
    GLine = Done
End Function

Function GLineFour() As String
    Gallery_ "GALLERY.LINE", 9, 9, "A1:E5"
    GLineFour = Done
End Function

Function GPie() As String
    Gallery_ "GALLERY.PIE", 1, 2
    Gallery_ "GALLERY.PIE", 5, 8
    GPie = Done
End Function

Function GRadar() As String
    Gallery_ "GALLERY.RADAR", 1, 7
    GRadar = Done
End Function

Function GScatter() As String
    Gallery_ "GALLERY.SCATTER", 1, 7
    GScatter = Done
End Function

Function GRing() As String
    Gallery_ "GALLERY.DOUGHNUT", 1, 2
    Gallery_ "GALLERY.DOUGHNUT", 5, 8
    GRing = Done
End Function

Function GArea3() As String
    Gallery_ "GALLERY.3D.AREA", 1, 9
    GArea3 = Done
End Function

Function GBar3() As String
    Gallery_ "GALLERY.3D.BAR", 1, 6
    GBar3 = Done
End Function

Function GColumn3() As String
    Gallery_ "GALLERY.3D.COLUMN", 1, 9
    GColumn3 = Done
End Function

Function GLine3() As String
    Gallery_ "GALLERY.3D.LINE", 1, 5
    GLine3 = Done
End Function

Function GPie3() As String
    Gallery_ "GALLERY.3D.PIE", 1, 2
    Gallery_ "GALLERY.3D.PIE", 5, 8
    GPie3 = Done
End Function

Function GSurface() As String
    Gallery_ "GALLERY.3D.SURFACE", 1, 5
    GSurface = Done
End Function

Function Combined() As String
    Gallery_ "COMBINATION", 1, 6
    Combined = Done
End Function

Function CombinedOther() As String
    Gallery_ "COMBINATION", 1, 1, "A1:B5"
    Gallery_ "COMBINATION", 1, 5, "A1:E5"
    Gallery_ "COMBINATION", 1, 6, "A1:F5"
    CombinedOther = Done
End Function

Function Overlaid() As String
    Dim c As Chart
    Set c = Fresh_(51)
    Say_ "ADD.OVERLAY()"
    P Look(c)
    Say_ "DELETE.OVERLAY()"
    P Look(c)
    Say_ "DELETE.OVERLAY()"
    Drop_ c
    Set c = Fresh_(51, "A1:F5")
    Say_ "ADD.OVERLAY()"
    P Look(c)
    Drop_ c
    Overlaid = Done
End Function

Function WArea() As String
    Wizard_ 1, 1, 6
    WArea = Done
End Function

Function WBar() As String
    Wizard_ 2, 1, 11
    WBar = Done
End Function

Function WColumn() As String
    Wizard_ 3, 1, 11
    WColumn = Done
End Function

Function WLine() As String
    Wizard_ 4, 1, 11
    WLine = Done
End Function

Function WPie() As String
    Wizard_ 5, 1, 8
    WPie = Done
End Function

Function WRadar() As String
    Wizard_ -4151, 1, 7
    WRadar = Done
End Function

Function WPoints() As String
    Wizard_ -4169, 1, 7
    WPoints = Done
End Function

Function WArea3() As String
    Wizard_ -4098, 1, 9
    WArea3 = Done
End Function

Function WBar3() As String
    Wizard_ -4099, 1, 6
    WBar3 = Done
End Function

Function WColumn3() As String
    Wizard_ -4100, 1, 9
    WColumn3 = Done
End Function

Function WLine3() As String
    Wizard_ -4101, 1, 5
    WLine3 = Done
End Function

Function WPie3() As String
    Wizard_ -4102, 1, 8
    WPie3 = Done
End Function

Function WSurface() As String
    Wizard_ -4103, 1, 5
    WSurface = Done
End Function

Function WCombined() As String
    Wizard_ -4111, 1, 7
    WCombined = Done
End Function

Function WRing() As String
    Wizard_ -4120, 1, 8
    WRing = Done
End Function

Function WOne() As String
    Wizard_ 3, 1, 2, "A1:B5"
    Wizard_ 1, 1, 1, "A1:B5"
    Wizard_ 5, 2, 3, "A1:B5"
    Wizard_ -4111, 1, 1, "A1:B5"
    WOne = Done
End Function

Function WMore() As String
    Wizard_ 4, 8, 9, "A1:E5"
    Wizard_ 4, 9, 9, "A1:F5"
    Wizard_ -4111, 1, 6, "A1:E5"
    Wizard_ -4111, 2, 6, "A1:F5"
    WMore = Done
End Function

Function WNoFormat() As String
    Dim k, c As Chart
    For Each k In Array(1, 2, 3, 4, 5, -4151, -4169, -4098, -4099, -4100, -4101, -4102, -4103)
        Set c = Fresh_(51)
        c.ChartWizard Gallery:=k
        P CStr(k) & ": " & Look(c)
        Drop_ c
    Next
    WNoFormat = Done
End Function

Function AColumn() As String
    Auto_ 3, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 0, 11, -1
    AColumn = Done
End Function

Function ABar() As String
    Auto_ 2, 1, 3, 7, 10, -1
    Auto_ -4099, 1, 2, 3, 4, 5, 6, -1
    ABar = Done
End Function

Function AOthers() As String
    Dim k
    For Each k In Array(1, 4, 5, -4120, -4151, -4169, -4098, -4100, -4101, -4102, -4103, -4111)
        Auto_ k, 4, -1
    Next
    AOthers = Done
End Function

Function CByCommand() As String
    Dim c As Chart
    Set c = Fresh_(51)
    Say_ "CHART.WIZARD(TRUE,,4,6)"
    P Look(c)
    Drop_ c
    Set c = Fresh_(51)
    Say_ "CHART.WIZARD(TRUE,,15,4)"
    P Look(c)
    Drop_ c
    Set c = Fresh_(51)
    Say_ "CHART.WIZARD(TRUE,,8,2)"
    P Look(c)
    Drop_ c
    Set c = Fresh_(51)
    Say_ "CHART.WIZARD(TRUE,,14,2)"
    P Look(c)
    Drop_ c
    Set c = Fresh_(51)
    Say_ "CHART.WIZARD(TRUE,,6,1)"
    P Look(c)
    Drop_ c
    Set c = Fresh_(51)
    Say_ "CHART.WIZARD(TRUE,,3)"
    P Look(c)
    Drop_ c
    Set c = Fresh_(51)
    Say_ "CHART.WIZARD(TRUE,,3,99)"
    P Look(c)
    Drop_ c
    Set c = Fresh_(51)
    Say_ "CHART.WIZARD(TRUE,,99,1)"
    P Look(c)
    Drop_ c
    Set c = Fresh_(51)
    Say_ "CHART.WIZARD()"
    P Look(c)
    Drop_ c
    CByCommand = Done
End Function

Function CWhole() As String
    Dim c As Chart
    Set c = Fresh_(51)
    Say_ "CHART.WIZARD(TRUE,'Data'!R1C1:R5C3,3,1,2,1,1,2,""Title"",""X"",""Y"")"
    P Look(c)
    Drop_ c
    Set c = Fresh_(51)
    Say_ "CHART.WIZARD(,'Data'!R1C1:R5C4,4,2,1)"
    P Look(c)
    Drop_ c
    Set c = Fresh_(51)
    Say_ "CHART.WIZARD(TRUE,,1,3,,,,1)"
    P Look(c)
    Drop_ c
    CWhole = Done
End Function
