' The commands of Excel 4 on charts: what is selected by its name, legends, axes, grids, texts, looks, views, series, and what today's Excel refuses.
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

Private Function Part_(ByVal o As Object, ByVal n As String) As Object
    On Error Resume Next
    Set Part_ = CallByName(o, n, VbGet)
End Function

' What is selected, with the members named: those of its line, its ground and its letters behind a point.
Private Function Chosen_(ByVal members As String) As String
    Dim o As Object, n, t, i, x As Object
    On Error Resume Next
    Set o = Selection
    If o Is Nothing Then Chosen_ = "nothing": Exit Function
    t = TypeName(o)
    For Each n In Split(members, " ")
        Set x = o
        i = InStr(n, ".")
        If i > 0 Then Set x = Nothing: Set x = Part_(o, Left(n, i - 1))
        If Not x Is Nothing Then t = t & " " & n & "=" & V(x, Mid(n, i + 1))
    Next
    Chosen_ = t
    Err.Clear
End Function

' Commands on a chart of its own, then what it is like and what is selected.
Private Sub Try_(ByVal commands As String, Optional ByVal members As String = "", Optional ByVal kind As Long = 51, Optional ByVal looks As Boolean = True, Optional ByVal cells As String = "A1:D5")
    Dim c As Chart
    Set c = Fresh_(kind, cells)
    Say_ commands
    If looks Then P Look(c)
    P Chosen_(members)
    Drop_ c
End Sub

Function Selecting() As String
    Try_ "SELECT(""Chart"");;SELECTION()", "", 51, False
    Try_ "SELECT(""Plot"");;SELECTION()", "", 51, False
    Try_ "SELECT(""Legend"");;SELECTION()", "", 51, False
    Try_ "SELECT(""Axis 1"");;SELECTION()", "", 51, False
    Try_ "SELECT(""Axis 2"");;SELECTION()", "", 51, False
    Try_ "SELECT(""Axis 3"");;SELECTION()", "", 51, False
    Try_ "SELECT(""Title"");;SELECTION()", "", 51, False
    Try_ "SELECT(""S2"");;SELECTION()", "", 51, False
    Try_ "SELECT(""s2"");;SELECTION()", "", 51, False
    Try_ "SELECT(""S 2"");;SELECTION()", "", 51, False
    Try_ "SELECT(""S9"");;SELECTION()", "", 51, False
    Try_ "SELECT(""S1P2"");;SELECTION()", "", 51, False
    Try_ "SELECT(""Gridline 1"");;SELECTION()", "", 51, False
    Try_ "SELECT(""Gridline 3"");;SELECTION()", "", 51, False
    Try_ "SELECT(""Legend Entry 2"");;SELECTION()", "", 51, False
    Try_ "SELECT(""Legend Marker 2"");;SELECTION()", "", 51, False
    Try_ "SELECT(""Text S1P1"");;SELECTION()", "", 51, False
    Try_ "SELECT(""Floor"");;SELECTION()", "", 51, False
    Try_ "SELECT(""X"");;SELECTION()", "", 51, False
    Try_ "SELECT("""");;SELECTION()", "", 51, False
    Try_ "SELECT(""Corners"");;SELECTION()", "", 51, False
    Selecting = Done
End Function

Function SelectingPoints() As String
    Try_ "SELECT(""S1P2"",TRUE);;SELECTION()", "", 51, False
    Try_ "SELECT(""S1P9"",TRUE);;SELECTION()", "", 51, False
    Try_ "SELECT();;SELECTION()", "", 51, False
    Try_ "SELECT('Data'!R1C1);;SELECTION()", "", 51, False
    SelectingPoints = Done
End Function

Function SelectingDeep() As String
    Try_ "SELECT(""Walls"");;SELECTION()", "", -4100, False
    Try_ "SELECT(""Floor"");;SELECTION()", "", -4100, False
    Try_ "SELECT(""Axis 3"");;SELECTION()", "", -4100, False
    Try_ "SELECT(""Corners"");;SELECTION()", "", -4100, False
    SelectingDeep = Done
End Function

Function SelectingMore() As String
    Try_ "GRIDLINES(TRUE,TRUE,TRUE,TRUE);;SELECT(""Gridline 2"");;SELECTION()"
    Try_ "GRIDLINES(TRUE,TRUE,TRUE,TRUE);;SELECT(""Gridline 3"");;SELECTION()"
    Try_ "GRIDLINES(TRUE,TRUE,TRUE,TRUE);;SELECT(""Gridline 4"");;SELECTION()"
    Try_ "GALLERY.LINE(7);;SELECT(""Hiloline 1"");;SELECTION()"
    Try_ "GALLERY.AREA(3);;SELECT(""Dropline 1"");;SELECTION()"
    Try_ "GALLERY.COLUMN(9);;SELECT(""Seriesline 1"");;SELECTION()"
    Try_ "GALLERY.COLUMN(9);;SELECT(""Seriesline1"");;SELECTION()"
    Try_ "ADD.OVERLAY();;SELECT(""Axis 4"");;SELECTION()"
    Try_ "SELECT.CHART();;SELECTION()"
    Try_ "SELECT.PLOT.AREA();;SELECTION()"
    SelectingMore = Done
End Function

Function Attached() As String
    Try_ "ATTACH.TEXT(1);;SELECTION()", "Text"
    Try_ "ATTACH.TEXT(2);;SELECTION()", "Text"
    Try_ "ATTACH.TEXT(3);;SELECTION()", "Text"
    Try_ "ATTACH.TEXT(4,2,3);;SELECTION()", "Text"
    Try_ "ATTACH.TEXT(4);;SELECTION()", "Text"
    Try_ "ATTACH.TEXT(4,9,1);;SELECTION()", "Text"
    Try_ "ATTACH.TEXT(5);;SELECTION()", "Text"
    Try_ "ATTACH.TEXT(6);;SELECTION()", "Text"
    Try_ "ATTACH.TEXT(1);;ATTACH.TEXT(1)"
    Attached = Done
End Function

Function AttachedAgain() As String
    Try_ "ATTACH.TEXT(1);;SELECT(""Chart"");;SELECT(""Title"");;SELECTION()"
    Try_ "ATTACH.TEXT(2);;SELECT(""Text Axis 1"");;SELECTION()"
    Try_ "ATTACH.TEXT(3);;SELECT(""Text Axis 2"");;SELECTION()"
    Try_ "ATTACH.TEXT(4,2,3);;SELECT(""Text S2P3"");;SELECTION()"
    Try_ "ATTACH.TEXT(4,2,3);;SELECT(""Text S2"");;SELECTION()"
    AttachedAgain = Done
End Function

Function AttachedDeep() As String
    Try_ "ATTACH.TEXT(2)", "Text", -4100
    Try_ "ATTACH.TEXT(3)", "Text", -4100
    Try_ "ATTACH.TEXT(4)", "Text", -4100
    Try_ "ATTACH.TEXT(5,1,2)", "Text", -4100
    AttachedDeep = Done
End Function

Function Legends() As String
    Try_ "SELECT(""Legend"");;FORMAT.LEGEND(1)", "Position"
    Try_ "SELECT(""Legend"");;FORMAT.LEGEND(2)", "Position"
    Try_ "SELECT(""Legend"");;FORMAT.LEGEND(3)", "Position"
    Try_ "SELECT(""Legend"");;FORMAT.LEGEND(4)", "Position"
    Try_ "SELECT(""Legend"");;FORMAT.LEGEND(5)", "Position"
    Try_ "FORMAT.LEGEND(1)"
    Try_ "LEGEND(TRUE);;SELECTION()"
    Try_ "LEGEND();;LEGEND();;SELECTION()"
    Try_ "SELECT(""Legend"");;LEGEND(FALSE);;SELECTION()"
    Legends = Done
End Function

Function AxesShown() As String
    Try_ "AXES(FALSE,FALSE)"
    Try_ "AXES(FALSE)"
    Try_ "AXES(,FALSE)"
    Try_ "AXES(TRUE,FALSE,TRUE)", "", -4100
    Try_ "AXES(FALSE,FALSE);;GALLERY.COLUMN(1)"
    AxesShown = Done
End Function

Function Grids() As String
    Try_ "GRIDLINES()"
    Try_ "GRIDLINES(,,FALSE)"
    Try_ "GRIDLINES(FALSE,FALSE,FALSE,FALSE);;GALLERY.COLUMN(1)"
    Try_ "GRIDLINES(FALSE,FALSE,FALSE,FALSE);;GALLERY.COLUMN(6)"
    Try_ "GRIDLINES(TRUE,TRUE,TRUE,TRUE);;GALLERY.COLUMN(1)"
    Try_ "GRIDLINES(TRUE,TRUE,TRUE,TRUE);;GALLERY.LINE(1)"
    Try_ "GRIDLINES(TRUE,TRUE,TRUE,TRUE);;GALLERY.3D.COLUMN(5)"
    Try_ "GRIDLINES(TRUE,FALSE,TRUE,FALSE,TRUE,FALSE)", "", -4100
    Grids = Done
End Function

Function GalleryKeeps() As String
    Try_ "LEGEND(FALSE);;GALLERY.COLUMN(1)"
    Try_ "ATTACH.TEXT(1);;GALLERY.COLUMN(1)"
    Try_ "ATTACH.TEXT(2);;GALLERY.LINE(1)"
    Try_ "COMBINATION(1);;DELETE.OVERLAY()"
    Try_ "COMBINATION(1);;GALLERY.COLUMN(1,TRUE)"
    Try_ "COMBINATION(1);;GALLERY.COLUMN(1,FALSE)"
    Try_ "COMBINATION(1);;GALLERY.BAR(3)"
    GalleryKeeps = Done
End Function

Function Scales() As String
    Try_ "SELECT(""Axis 1"");;SCALE(0,20,5,1,2,FALSE,TRUE,FALSE)", "MinimumScale MaximumScale MajorUnit MinorUnit CrossesAt Crosses ReversePlotOrder ScaleType"
    Try_ "SELECT(""Axis 1"");;SCALE(,,,,,TRUE)", "MinimumScale MaximumScale MajorUnit ScaleType"
    Try_ "SELECT(""Axis 1"");;SCALE(TRUE,30,TRUE,TRUE,TRUE,FALSE,FALSE,TRUE)", "MinimumScale MaximumScale MajorUnit Crosses ReversePlotOrder ScaleType"
    Try_ "SELECT(""Axis 2"");;SCALE(2,2,1,TRUE,FALSE,TRUE)", "CrossesAt Crosses ReversePlotOrder TickLabelSpacing TickMarkSpacing AxisBetweenCategories"
    Try_ "SELECT(""Axis 2"");;SCALE(,,,FALSE,TRUE)", "Crosses ReversePlotOrder TickLabelSpacing TickMarkSpacing AxisBetweenCategories"
    Try_ "SCALE(1)"
    Scales = Done
End Function

Function PatternsOfAxes() As String
    Try_ "SELECT(""Axis 1"");;PATTERNS(0,1,3,3,4,2,3)", "Border.LineStyle Border.ColorIndex Border.Weight MajorTickMark MinorTickMark TickLabelPosition"
    Try_ "SELECT(""Axis 1"");;PATTERNS(2)", "Border.LineStyle MajorTickMark MinorTickMark TickLabelPosition"
    Try_ "SELECT(""Gridline 1"");;PATTERNS(0,2,5,1)", "Border.LineStyle Border.ColorIndex Border.Weight"
    PatternsOfAxes = Done
End Function

Function PatternsOfAreas() As String
    Try_ "SELECT(""S1"");;PATTERNS(0,1,3,3,FALSE,0,1,5,6)", "Border.LineStyle Border.ColorIndex Border.Weight Interior.ColorIndex Interior.Pattern Shadow"
    Try_ "SELECT(""S1"");;PATTERNS(1,,,,TRUE,2)", "Shadow Interior.ColorIndex"
    Try_ "SELECT(""S1"");;PATTERNS(0,4,5,2,FALSE,0,4,3,6,TRUE)", "Border.LineStyle Border.ColorIndex Border.Weight Interior.ColorIndex Interior.Pattern Interior.PatternColorIndex InvertIfNegative"
    Try_ "SELECT(""Plot"");;PATTERNS(0,1,3,3,FALSE,0,1,5,6)", "Border.LineStyle Border.ColorIndex Border.Weight Interior.ColorIndex Interior.Pattern"
    Try_ "SELECT(""Chart"");;PATTERNS(0,1,3,3,TRUE,0,1,5,6)", "Border.LineStyle Border.ColorIndex Border.Weight Interior.ColorIndex Interior.Pattern Shadow"
    PatternsOfAreas = Done
End Function

Function PatternsOfLines() As String
    Try_ "SELECT(""S1"");;PATTERNS(0,1,3,3,0,2,4,5,FALSE,TRUE)", "MarkerStyle MarkerForegroundColorIndex MarkerBackgroundColorIndex Border.LineStyle Border.ColorIndex Border.Weight", 65
    Try_ "SELECT(""S1"");;PATTERNS(0,3,3,4,2)", "MarkerStyle Border.LineStyle Border.ColorIndex Border.Weight", 65
    Try_ "SELECT(""S1"");;PATTERNS(2,,,,0,9,3,0)", "MarkerStyle MarkerForegroundColorIndex Border.LineStyle", 65
    PatternsOfLines = Done
End Function

Function Letters() As String
    Try_ "ATTACH.TEXT(1);;FORMAT.FONT(3,1,FALSE,""Arial"",20,TRUE,TRUE,TRUE,TRUE)", "Font.Name Font.Size Font.Bold Font.Italic Font.Underline Font.Strikethrough"
    Try_ "SELECT(""Legend"");;FORMAT.FONT(,,,""Arial"",14)", "Font.Name Font.Size"
    Try_ "SELECT(""S1"");;FORMAT.FONT(3)"
    Try_ "SELECT(""Chart"");;FORMAT.FONT(,,,""Arial"",14)", "Font.Name Font.Size"
    Try_ "SELECT(""Legend"");;FONT.PROPERTIES(""Arial"",""Fett"",14)", "Font.Name"
    Letters = Done
End Function

Function Texts() As String
    Try_ "ATTACH.TEXT(1);;FORMULA(""Sales"")", "Text"
    Try_ "ATTACH.TEXT(1);;FORMULA(""='Data'!R1C2"")", "Text"
    Try_ "ATTACH.TEXT(1);;FORMULA(""=""""Sales"""""")", "Text"
    Try_ "ATTACH.TEXT(1);;FORMAT.TEXT(3,1,2)"
    Try_ "ATTACH.TEXT(1);;ALIGNMENT(3,,1,1)"
    Texts = Done
End Function

Function Views() As String
    Try_ "VIEW.3D(20,40,60,FALSE,80,FALSE)", "", -4100
    Try_ "VIEW.3D(20,40,60,TRUE,80,TRUE)", "", -4100
    Try_ "VIEW.3D(45)", "", -4100
    Try_ "VIEW.3D(100)", "", -4100
    Try_ "VIEW.3D()", "", -4100
    Try_ "VIEW.3D(,,,FALSE)", "", -4100
    Try_ "VIEW.3D(20)"
    Views = Done
End Function

Function ErrorBars() As String
    Try_ "SELECT(""S1"");;ERRORBAR.Y(1,1,2)", "HasErrorBars"
    Try_ "SELECT(""S1"");;ERRORBAR.Y(2,2,10)", "HasErrorBars"
    Try_ "SELECT(""S1"");;ERRORBAR.Y(4)", "HasErrorBars"
    Try_ "SELECT(""S1"");;ERRORBAR.Y(3,3,1)", "HasErrorBars"
    Try_ "SELECT(""S1"");;ERRORBAR.Y(1,4)", "HasErrorBars"
    Try_ "SELECT(""S1"");;ERRORBAR.Y()", "HasErrorBars"
    Try_ "ERRORBAR.Y(1,1,2)"
    ErrorBars = Done
End Function

Function SeriesEdited() As String
    Dim c As Chart, s As Series
    Dim k
    For Each k In Array("2,,,'Data'!R2C5:R5C5", "0,""New"",,'Data'!R2C5:R5C5", "0,""New"",,'Data'!R2C5:R5C5,,1", "2,""Two""", "1,,'Data'!R2C5:R5C5", "", "4")
        Set c = Fresh_(51)
        Say_ "EDIT.SERIES(" & k & ")"
        For Each s In c.SeriesCollection
            P s.Name & " " & s.Formula
        Next
        Drop_ c
    Next
    SeriesEdited = Done
End Function

Function Gone() As String
    Try_ "SELECT(""S1"");;DATA.LABEL(2)"
    Try_ "SELECT(""S1"");;CHART.TREND(1)"
    Try_ "SELECT(""S1"");;SERIES.AXES(2)"
    Try_ "SERIES.ORDER(1,1,3)"
    Try_ "INSERT.TITLE(TRUE,TRUE,TRUE)"
    Try_ "SELECT(""Legend"");;FORMAT.MOVE(10,20)"
    Try_ "SELECT(""Legend"");;FORMAT.SIZE(100,50)"
    Try_ "CHART.ADD.DATA('Data'!R1C5:R5C5,2,TRUE,FALSE)"
    Try_ "INSERTDATATABLE()"
    Try_ "CHART.TABLE()"
    Try_ "DATA.TABLE()"
    Try_ "SELECT(""S2"");;DELETE.OBJECT()"
    Try_ "SELECT(""Legend"");;EDIT.DELETE()"
    Try_ "SELECT(""Legend"");;DELETE.FORMAT(""0"")"
    Try_ "SELECT(""Axis 1"");;FORMAT.NUMBER(""0,00"")"
    Gone = Done
End Function

Function Cleared() As String
    Try_ "SELECT(""S2"");;CLEAR(1)"
    Try_ "SELECT(""S2"");;CLEAR()"
    Try_ "SELECT(""Legend"");;CLEAR(1)"
    Try_ "ATTACH.TEXT(1);;CLEAR(1)"
    Try_ "SELECT(""Chart"");;CLEAR(3)"
    Cleared = Done
End Function

Function OnAChart() As String
    Try_ "OPTIONS.CHART(2,FALSE,TRUE)"
    Try_ "OPTIONS.CHART(3)"
    Try_ "ACTIVE.CELL()"
    Try_ "GET.CELL(1)"
    Try_ "GET.CHART.ITEM(1);;GET.CHART.ITEM(2)"
    OnAChart = Done
End Function
