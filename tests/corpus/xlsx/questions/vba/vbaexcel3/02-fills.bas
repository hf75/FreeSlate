' The fill, the line and the colors of shapes.
Option Explicit

Private Function One(ws As Worksheet, Optional kind As Long = 1) As Shape
    Set ws = Fresh
    Set One = ws.Shapes.AddShape(kind, 10, 10, 100, 60)
End Function

Private Sub Color(c As Object)
    Q c, "RGB", "Type", "SchemeColor", "ObjectThemeColor", "TintAndShade", "Brightness"
End Sub

Private Sub Fill(f As Object)
    Q f, "Visible", "Type", "Transparency", "Pattern", "GradientColorType", "GradientStyle", "GradientVariant", "GradientDegree", "PresetGradientType", "GradientAngle"
    Q f, "TextureType", "PresetTexture", "TextureName", "TextureTile", "RotateWithObject", "TextureOffsetX", "TextureHorizontalScale", "TextureAlignment"
End Sub

Function Plain() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set s = One(ws)
    Fill s.Fill
    Color s.Fill.ForeColor
    Color s.Fill.BackColor
    s.Fill.ForeColor.RGB = RGB(255, 0, 0)
    Color s.Fill.ForeColor
    Fill s.Fill
    s.Fill.ForeColor.RGB = vbYellow
    P s.Fill.ForeColor.RGB
    P s.Fill.ForeColor
    s.Fill.ForeColor.ObjectThemeColor = msoThemeColorAccent2
    Color s.Fill.ForeColor
    s.Fill.ForeColor.TintAndShade = 0.4
    Color s.Fill.ForeColor
    s.Fill.ForeColor.Brightness = -0.25
    Color s.Fill.ForeColor
    s.Fill.ForeColor.Brightness = 0.6
    Color s.Fill.ForeColor
    s.Fill.ForeColor.SchemeColor = 10
    Color s.Fill.ForeColor
    s.Fill.ForeColor.SchemeColor = 53
    Color s.Fill.ForeColor
    s.Fill.ForeColor.ObjectThemeColor = msoThemeColorText1
    Color s.Fill.ForeColor
    s.Fill.ForeColor.ObjectThemeColor = msoThemeColorBackground1
    Color s.Fill.ForeColor
    s.Fill.ForeColor.ObjectThemeColor = msoThemeColorLight1
    Color s.Fill.ForeColor
    s.Fill.ForeColor.ObjectThemeColor = 0: Er
    Color s.Fill.ForeColor
    s.Fill.ForeColor.ObjectThemeColor = 99: Er
    s.Fill.ForeColor.RGB = -1: Er
    P s.Fill.ForeColor.RGB
    s.Fill.ForeColor.RGB = &H1FFFFFF: Er
    P s.Fill.ForeColor.RGB
    Plain = Done()
End Function

Function Seen() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set s = One(ws)
    s.Fill.Visible = msoFalse
    Fill s.Fill
    Color s.Fill.ForeColor
    s.Fill.Visible = msoTrue
    Fill s.Fill
    Color s.Fill.ForeColor
    s.Fill.ForeColor.RGB = RGB(1, 2, 3)
    s.Fill.Visible = msoFalse
    P s.Fill.ForeColor.RGB
    s.Fill.Visible = msoTrue
    P s.Fill.ForeColor.RGB
    s.Fill.Visible = msoFalse
    s.Fill.ForeColor.RGB = RGB(9, 9, 9)
    P s.Fill.Visible
    P s.Fill.ForeColor.RGB
    s.Fill.Transparency = 0.3
    P s.Fill.Transparency
    s.Fill.Transparency = 1.5: Er
    P s.Fill.Transparency
    s.Fill.Transparency = -1: Er
    P s.Fill.Transparency
    s.Fill.Solid
    Fill s.Fill
    P s.Fill.ForeColor.RGB
    s.Fill.ForeColor.RGB = RGB(4, 5, 6)
    P s.Fill.Transparency
    Seen = Done()
End Function

Function Gradients() As String
    Dim ws As Worksheet, s As Shape, i As Long, st As Object
    On Error Resume Next
    Set s = One(ws)
    s.Fill.ForeColor.RGB = RGB(255, 0, 0)
    s.Fill.BackColor.RGB = RGB(0, 0, 255)
    s.Fill.TwoColorGradient msoGradientHorizontal, 1
    Fill s.Fill
    Color s.Fill.ForeColor
    Color s.Fill.BackColor
    P s.Fill.GradientStops.Count
    For i = 1 To s.Fill.GradientStops.Count
        Ps s.Fill.GradientStops(i).Position, s.Fill.GradientStops(i).Color.RGB, s.Fill.GradientStops(i).Transparency
    Next
    s.Fill.TwoColorGradient msoGradientVertical, 2
    Fill s.Fill
    For i = 1 To s.Fill.GradientStops.Count
        Ps s.Fill.GradientStops(i).Position, s.Fill.GradientStops(i).Color.RGB
    Next
    s.Fill.TwoColorGradient msoGradientDiagonalUp, 3
    Fill s.Fill
    For i = 1 To s.Fill.GradientStops.Count
        Ps s.Fill.GradientStops(i).Position, s.Fill.GradientStops(i).Color.RGB
    Next
    s.Fill.TwoColorGradient msoGradientFromCenter, 1
    Fill s.Fill
    s.Fill.OneColorGradient msoGradientHorizontal, 1, 0.2
    Fill s.Fill
    For i = 1 To s.Fill.GradientStops.Count
        Ps s.Fill.GradientStops(i).Position, s.Fill.GradientStops(i).Color.RGB
    Next
    s.Fill.PresetGradient msoGradientHorizontal, 1, msoGradientBrass
    Fill s.Fill
    For i = 1 To s.Fill.GradientStops.Count
        Ps s.Fill.GradientStops(i).Position, s.Fill.GradientStops(i).Color.RGB
    Next
    s.Fill.TwoColorGradient msoGradientHorizontal, 1
    s.Fill.GradientAngle = 45: Er
    P s.Fill.GradientAngle
    P s.Fill.GradientStyle
    s.Fill.GradientStops.Insert RGB(0, 255, 0), 0.5
    P s.Fill.GradientStops.Count
    For Each st In s.Fill.GradientStops
        Ps st.Position, st.Color.RGB
    Next
    s.Fill.GradientStops(2).Color.RGB = RGB(9, 8, 7)
    s.Fill.GradientStops(2).Position = 0.3
    s.Fill.GradientStops(2).Transparency = 0.5
    Ps s.Fill.GradientStops(2).Position, s.Fill.GradientStops(2).Color.RGB, s.Fill.GradientStops(2).Transparency
    s.Fill.GradientStops.Delete 2
    P s.Fill.GradientStops.Count
    s.Fill.GradientStops.Delete 1: Er
    s.Fill.Solid
    P s.Fill.GradientStops.Count: Er
    Gradients = Done()
End Function

Function Styles() As String
    Dim ws As Worksheet, s As Shape, i As Long, k As Long
    On Error Resume Next
    Set s = One(ws)
    s.Fill.ForeColor.RGB = RGB(255, 0, 0)
    s.Fill.BackColor.RGB = RGB(0, 0, 255)
    For i = 1 To 7
        For k = 1 To 4
            s.Fill.TwoColorGradient i, k
            Er
            Ps i, k, s.Fill.GradientStyle, s.Fill.GradientVariant, s.Fill.GradientStops.Count, s.Fill.GradientStops(1).Color.RGB
            Ps s.Fill.GradientAngle: Er
        Next
    Next
    Styles = Done()
End Function

Function Patterns() As String
    Dim ws As Worksheet, s As Shape, i As Long
    On Error Resume Next
    Set s = One(ws)
    s.Fill.Patterned msoPatternDarkVertical
    Fill s.Fill
    Color s.Fill.ForeColor
    Color s.Fill.BackColor
    s.Fill.ForeColor.RGB = RGB(1, 2, 3)
    s.Fill.BackColor.RGB = RGB(3, 2, 1)
    Color s.Fill.ForeColor
    Color s.Fill.BackColor
    For i = 1 To 55
        s.Fill.Patterned i
        If Err.Number <> 0 Then T i & " E" & Err.Number Else P s.Fill.Pattern
        Err.Clear
    Next
    s.Fill.PresetTextured msoTextureGranite: Er
    Fill s.Fill
    s.Fill.ForeColor.RGB = vbRed
    Fill s.Fill
    Patterns = Done()
End Function

Function Lines() As String
    Dim ws As Worksheet, s As Shape, i As Long
    On Error Resume Next
    Set s = One(ws)
    Q s.Line, "Visible", "Weight", "DashStyle", "Style", "Transparency", "Pattern", "InsetPen", "BeginArrowheadStyle", "BeginArrowheadLength", "BeginArrowheadWidth", "EndArrowheadStyle"
    Color s.Line.ForeColor
    Color s.Line.BackColor
    s.Line.ForeColor.RGB = RGB(0, 128, 0)
    s.Line.Weight = 2.25
    Q s.Line, "Visible", "Weight", "DashStyle", "Style"
    Color s.Line.ForeColor
    For i = 1 To 13
        s.Line.DashStyle = i
        If Err.Number <> 0 Then T i & " E" & Err.Number Else P s.Line.DashStyle
        Err.Clear
    Next
    For i = 1 To 6
        s.Line.Style = i
        If Err.Number <> 0 Then T i & " E" & Err.Number Else P s.Line.Style
        Err.Clear
    Next
    s.Line.Visible = msoFalse
    Q s.Line, "Visible", "Weight", "DashStyle", "Style"
    s.Line.Visible = msoTrue
    Q s.Line, "Visible", "Weight", "DashStyle", "Style"
    Color s.Line.ForeColor
    s.Line.Visible = msoFalse
    s.Line.Weight = 5
    P s.Line.Visible
    s.Line.Visible = msoFalse
    s.Line.ForeColor.RGB = 5
    P s.Line.Visible
    s.Line.Weight = -1: Er
    P s.Line.Weight
    s.Line.Weight = 2000: Er
    P s.Line.Weight
    s.Line.Weight = 0: Er
    P s.Line.Weight
    s.Line.Transparency = 0.5
    P s.Line.Transparency
    s.Line.ForeColor.ObjectThemeColor = msoThemeColorAccent6
    Color s.Line.ForeColor
    P s.Line.Transparency
    s.Line.InsetPen = msoTrue: P s.Line.InsetPen
    s.Line.EndArrowheadStyle = msoArrowheadTriangle: Er: P s.Line.EndArrowheadStyle
    Lines = Done()
End Function

Function Arrows() As String
    Dim ws As Worksheet, s As Shape, i As Long
    On Error Resume Next
    Set ws = Fresh
    Set s = ws.Shapes.AddLine(10, 10, 100, 80)
    Q s.Line, "Visible", "Weight", "DashStyle", "Style", "Transparency", "Pattern", "InsetPen", "BeginArrowheadStyle", "BeginArrowheadLength", "BeginArrowheadWidth", "EndArrowheadStyle", "EndArrowheadLength", "EndArrowheadWidth"
    Color s.Line.ForeColor
    For i = 1 To 7
        s.Line.EndArrowheadStyle = i
        If Err.Number <> 0 Then T i & " E" & Err.Number Else P s.Line.EndArrowheadStyle
        Err.Clear
    Next
    s.Line.EndArrowheadStyle = msoArrowheadTriangle
    s.Line.EndArrowheadLength = msoArrowheadLong
    s.Line.EndArrowheadWidth = msoArrowheadWide
    s.Line.BeginArrowheadStyle = msoArrowheadOval
    s.Line.BeginArrowheadLength = msoArrowheadShort
    s.Line.BeginArrowheadWidth = msoArrowheadNarrow
    Q s.Line, "BeginArrowheadStyle", "BeginArrowheadLength", "BeginArrowheadWidth", "EndArrowheadStyle", "EndArrowheadLength", "EndArrowheadWidth"
    s.Line.EndArrowheadStyle = msoArrowheadNone
    Q s.Line, "EndArrowheadStyle", "EndArrowheadLength", "EndArrowheadWidth"
    s.Line.EndArrowheadLength = 9: Er
    Set s = ws.Shapes.AddTextbox(1, 10, 10, 60, 30)
    Q s.Line, "Visible", "Weight", "DashStyle", "Style"
    Color s.Line.ForeColor
    Color s.Fill.ForeColor
    Fill s.Fill
    Set s = ws.Shapes.AddLabel(1, 10, 10, 60, 30)
    Q s.Line, "Visible", "Weight", "DashStyle", "Style"
    Color s.Line.ForeColor
    Color s.Fill.ForeColor
    Fill s.Fill
    s.Line.Weight = 3
    Q s.Line, "Visible", "Weight", "DashStyle", "Style"
    Arrows = Done()
End Function

Function Theme() As String
    Dim ws As Worksheet, s As Shape, i As Long
    On Error Resume Next
    Set s = One(ws)
    For i = 0 To 17
        s.Fill.ForeColor.ObjectThemeColor = i
        If Err.Number <> 0 Then
            T i & " E" & Err.Number
            Err.Clear
        Else
            Ps i, s.Fill.ForeColor.ObjectThemeColor, s.Fill.ForeColor.RGB, s.Fill.ForeColor.SchemeColor, s.Fill.ForeColor.Type
        End If
    Next
    For i = 0 To 66
        s.Fill.ForeColor.SchemeColor = i
        If Err.Number <> 0 Then
            T i & " E" & Err.Number
            Err.Clear
        Else
            Ps i, s.Fill.ForeColor.RGB, s.Fill.ForeColor.SchemeColor, s.Fill.ForeColor.Type
        End If
    Next
    P ThisWorkbook.Theme.ThemeColorScheme.Colors(5).RGB: Er
    For i = 1 To 12
        Ps ThisWorkbook.Theme.ThemeColorScheme.Colors(i).RGB, ThisWorkbook.Theme.ThemeColorScheme.Colors(i).ThemeColorSchemeIndex: Er
    Next
    P ThisWorkbook.Theme.ThemeColorScheme.Colors(13).RGB: Er
    P ThisWorkbook.Theme.ThemeColorScheme.Count: Er
    P ThisWorkbook.Theme.ThemeFontScheme.MajorFont(1).Name: Er
    P ThisWorkbook.Theme.ThemeFontScheme.MinorFont.Item(msoThemeLatin).Name: Er
    P ThisWorkbook.Theme.ThemeFontScheme.MinorFont.Count: Er
    P TypeName(ThisWorkbook.Theme.ThemeEffectScheme): Er
    Theme = Done()
End Function

Function Tints() As String
    Dim ws As Worksheet, s As Shape, i As Long
    On Error Resume Next
    Set s = One(ws)
    For i = -10 To 10 Step 2
        s.Fill.ForeColor.ObjectThemeColor = msoThemeColorAccent1
        s.Fill.ForeColor.TintAndShade = i / 10
        Ps s.Fill.ForeColor.RGB, s.Fill.ForeColor.TintAndShade, s.Fill.ForeColor.Brightness: Er
        s.Fill.ForeColor.ObjectThemeColor = msoThemeColorAccent1
        s.Fill.ForeColor.Brightness = i / 10
        Ps s.Fill.ForeColor.RGB, s.Fill.ForeColor.TintAndShade, s.Fill.ForeColor.Brightness: Er
        s.Fill.ForeColor.RGB = RGB(200, 100, 50)
        s.Fill.ForeColor.TintAndShade = i / 10
        Ps s.Fill.ForeColor.RGB, s.Fill.ForeColor.TintAndShade, s.Fill.ForeColor.Brightness: Er
    Next
    s.Fill.ForeColor.TintAndShade = 2: Er
    s.Fill.ForeColor.Brightness = 2: Er
    Tints = Done()
End Function
