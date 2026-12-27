' Labels of charts in the form of shapes, gradients and pictures of the pieces of charts as macros of old ask for them.
Option Explicit

Private said As String

' What was said since the last time.
Private Function Told() As String
    Told = said
    said = ""
End Function

Private Sub W(ParamArray a())
    Dim i, s
    For i = LBound(a) To UBound(a)
        If IsObject(a(i)) Then
            s = s & " <" & TypeName(a(i)) & ">"
        ElseIf IsArray(a(i)) Then
            s = s & " array"
        ElseIf IsError(a(i)) Then
            s = s & " " & CStr(a(i))
        ElseIf IsEmpty(a(i)) Then
            s = s & " empty"
        ElseIf VarType(a(i)) = vbDouble Then
            s = s & " D" & Round(a(i), 2)
        ElseIf VarType(a(i)) = vbBoolean Then
            s = s & IIf(a(i), " yes", " no")
        Else
            s = s & " " & Left(TypeName(a(i)), 1) & CStr(a(i))
        End If
    Next
    said = said & Mid(s, 2) & vbLf
End Sub

Private Sub E(what As String)
    If Err.Number <> 0 Then said = said & what & " E" & Err.Number & vbLf
    Err.Clear
End Sub

Private Function Chart_On() As Chart
    Dim ws As Worksheet, c As Chart
    Set ws = Workbooks.Add(xlWBATWorksheet).Worksheets(1)
    ws.Range("A1:C4").Value = ws.Evaluate("{""x"",""S1"",""S2"";""a"",3,5;""b"",4,2;""c"",2,6}")
    Set c = ws.ChartObjects.Add(20, 80, 400, 250).Chart
    c.ChartType = xlColumnClustered
    c.SetSourceData ws.Range("A1:C4")
    Set Chart_On = c
End Function

Private Sub Shut(c As Chart)
    c.Parent.Parent.Parent.Close False
End Sub

Private Sub Form(o As Object, what As String)
    On Error Resume Next
    W what, o.Format.AutoShapeType: E what & " kind"
    W o.Format.Adjustments.Count: E what & " count"
    W o.Format.Adjustments(1): E what & " first"
End Sub

Public Function Forms() As String
    Dim c As Chart, s As Object, k
    On Error Resume Next
    Set c = Chart_On(): Set s = c.SeriesCollection(1)
    Form c.ChartArea, "area": Form s, "series": Form s.Points(1), "point"
    s.HasDataLabels = True
    Form s.DataLabels, "labels": Form s.DataLabels(1), "label"
    s.DataLabels.Format.AutoShapeType = msoShapeRectangularCallout: E "set all"
    Form s.DataLabels, "labels": Form s.DataLabels(1), "label"
    s.DataLabels.Format.Adjustments(1) = 0.3: E "adjust all"
    W s.DataLabels.Format.Adjustments(1), s.DataLabels(1).Format.Adjustments(1): E "adjusted"
    s.DataLabels(2).Format.AutoShapeType = msoShapeOval: E "set one"
    Form s.DataLabels, "labels": Form s.DataLabels(1), "first": Form s.DataLabels(2), "second"
    For Each k In Array(msoShapeRectangle, msoShapeRoundedRectangle, msoShapeCloudCallout, msoShapeLineCallout1, msoShapeRightArrow, msoShapeHeart, msoShape5pointStar, msoShapeMixed, msoShapeNotPrimitive, 0, 200)
        s.DataLabels(3).Format.AutoShapeType = k: E "kind " & k
        W k, s.DataLabels(3).Format.AutoShapeType, s.DataLabels(3).Format.Adjustments.Count: E "told " & k
    Next
    c.ChartArea.Format.AutoShapeType = msoShapeOval: E "area's"
    s.Format.AutoShapeType = msoShapeOval: E "series'"
    c.HasTitle = True: Form c.ChartTitle, "title": c.ChartTitle.Format.AutoShapeType = msoShapeOval: E "title's"
    c.HasLegend = True: Form c.Legend, "legend": Form c.PlotArea, "plot"
    Shut c
    Forms = Told()
End Function

Private Sub Painted(o As Object, what As String)
    Dim g As Object
    On Error Resume Next
    W what, o.Pattern, o.PatternThemeColor: E what & " theme"
    W o.PatternTintAndShade: E what & " tint"
    Set g = o.Gradient: E what & " gradient"
    If Not g Is Nothing Then
        W TypeName(g): W g.Degree: E what & " degree"
        W g.RectangleLeft: E what & " left"
        W g.ColorStops.Count: E what & " stops"
        W g.ColorStops(1).Position, g.ColorStops(1).Color, g.ColorStops(2).Color: E what & " stop"
        W TypeName(g.Parent), TypeName(g.ColorStops.Parent): E what & " parents"
    End If
End Sub

Public Function Grounds() As String
    Dim c As Chart, s As Object, i As Object, o As Shape
    On Error Resume Next
    Set c = Chart_On(): Set s = c.SeriesCollection(1): Set i = s.Interior
    i.Color = 255
    Painted i, "plain"
    i.PatternThemeColor = 5: E "set theme"
    i.PatternTintAndShade = 0.5: E "set tint"
    i.Pattern = xlPatternGray50: E "pattern"
    Painted i, "gray"
    i.PatternThemeColor = 5: E "set theme": W i.PatternThemeColor, i.PatternColor: E "read theme"
    i.PatternTintAndShade = 0.5: E "set tint": W i.PatternTintAndShade, i.PatternColor: E "read tint"
    i.Pattern = xlPatternLinearGradient: E "linear": Painted i, "linear"
    i.Pattern = xlPatternRectangularGradient: E "rectangular": Painted i, "rectangular"
    s.Format.Fill.TwoColorGradient msoGradientHorizontal, 1: E "two colors": Painted i, "two colors"
    i.Gradient.Degree = 45: E "set degree": W i.Gradient.Degree, s.Format.Fill.GradientAngle: E "read degree"
    i.Gradient.ColorStops(1).Color = 65280: E "set stop": W s.Format.Fill.GradientStops(1).Color.RGB: E "read stop"
    i.Gradient.ColorStops.Add 0.5: E "add stop": W s.Format.Fill.GradientStops.Count, i.Gradient.ColorStops.Count: E "count"
    i.Gradient.ColorStops.Clear: E "clear": W s.Format.Fill.GradientStops.Count: E "cleared"
    Painted c.ChartArea.Interior, "area"
    Shut c
    Set o = Workbooks.Add(xlWBATWorksheet).Worksheets(1).Shapes.AddShape(1, 10, 10, 100, 60)
    Set i = o.DrawingObject.Interior
    Painted i, "shape"
    o.Fill.TwoColorGradient msoGradientHorizontal, 1: Painted i, "shape's"
    i.Gradient.Degree = 30: E "set degree": W o.Fill.GradientAngle: E "angle"
    o.Parent.Parent.Close False
    Grounds = Told()
End Function

Private Function Picture() As String
    Dim f, b() As Byte, i, t
    Picture = Environ$("TEMP") & "\freeslate-looks.bmp"
    ' Four points: red, green, blue, white.
    t = "424D46000000000000003600000028000000020000000200000001001800000000001000000000000000000000000000000000000000FF0000FFFFFF00000000FF00FF000000"
    ReDim b(0 To Len(t) \ 2 - 1)
    For i = 0 To UBound(b): b(i) = CByte("&H" & Mid(t, 2 * i + 1, 2)): Next
    f = FreeFile
    Open Picture For Binary As #f: Put #f, , b: Close #f
End Function

Private Sub Pictured(o As Object, what As String)
    Dim p As Object
    On Error Resume Next
    Set p = o.Format.PictureFormat: E what
    If p Is Nothing Then Exit Sub
    W what, TypeName(p.Parent), p.Brightness, p.Contrast: E what & " light"
    W p.ColorType: E what & " type"
    W p.CropLeft, p.CropTop: E what & " crop"
    W p.TransparentBackground, p.TransparencyColor: E what & " transparent"
End Sub

Public Function Pictures() As String
    Dim c As Chart, s As Object, k As Object, path
    On Error Resume Next
    path = Picture()
    Set c = Chart_On(): Set s = c.SeriesCollection(1)
    Pictured s, "plain": Pictured c.ChartArea, "area"
    s.Format.PictureFormat.Brightness = 0.7: E "set on plain"
    s.Format.Fill.UserPicture path: E "picture"
    Pictured s, "picture": Pictured s.Points(1), "point"
    s.Format.PictureFormat.Brightness = 0.7: E "brightness": s.Format.PictureFormat.Contrast = 0.3: E "contrast"
    Pictured s, "lighter"
    s.Format.PictureFormat.ColorType = msoPictureGrayscale: E "gray": W s.Format.PictureFormat.ColorType: E "told gray"
    s.Format.PictureFormat.CropLeft = 5: E "crop": W s.Format.PictureFormat.CropLeft: E "cropped"
    s.Format.PictureFormat.IncrementBrightness 0.1: E "more": W s.Format.PictureFormat.Brightness: E "read more"
    c.HasLegend = True
    Set k = c.Legend.LegendEntries(1).LegendKey
    W k.PictureType, CDbl(k.PictureUnit), k.PictureUnit2: E "key"
    k.PictureType = xlStack: E "stack": W k.PictureType, s.PictureType: E "stacked"
    k.PictureType = xlStackScale: E "scale": k.PictureUnit2 = 2.5: E "unit": W k.PictureType, k.PictureUnit2, s.PictureUnit2: E "scaled"
    k.PictureUnit = 3: E "whole unit": W k.PictureUnit2, CDbl(s.PictureUnit): E "whole"
    Set k = c.Legend.LegendEntries(2).LegendKey
    W k.PictureType, CDbl(k.PictureUnit), k.PictureUnit2: E "second key"
    k.PictureType = xlStretch: E "stretch second": W k.PictureType: E "second told"
    Shut c
    Kill path
    Pictures = Told()
End Function
