' Shadow, glow, soft edge, reflection and depth of shapes.
Option Explicit

Private Function One(ws As Worksheet, Optional kind As Long = 1) As Shape
    Set ws = Fresh
    Set One = ws.Shapes.AddShape(kind, 10, 10, 100, 60)
End Function

Private Sub Shade(s As Object)
    Q s, "Visible", "Type", "Style", "Blur", "OffsetX", "OffsetY", "Transparency", "Size", "Obscured", "RotateWithShape"
    Q s.ForeColor, "RGB", "Type", "ObjectThemeColor"
End Sub

Function Shadows() As String
    Dim ws As Worksheet, s As Shape, i As Long
    On Error Resume Next
    Set s = One(ws)
    Shade s.Shadow
    s.Shadow.Visible = msoTrue
    Shade s.Shadow
    s.Shadow.OffsetX = 5
    s.Shadow.OffsetY = -3
    s.Shadow.Blur = 4
    s.Shadow.Transparency = 0.4
    s.Shadow.ForeColor.RGB = RGB(10, 20, 30)
    s.Shadow.Size = 105
    Shade s.Shadow
    s.Shadow.IncrementOffsetX 2
    s.Shadow.IncrementOffsetY 2
    Shade s.Shadow
    s.Shadow.Visible = msoFalse
    Shade s.Shadow
    s.Shadow.OffsetX = 3
    Shade s.Shadow
    s.Shadow.Style = msoShadowStyleInnerShadow: Er
    Shade s.Shadow
    s.Shadow.Obscured = msoTrue: Er
    P s.Shadow.Obscured
    s.Shadow.RotateWithShape = msoTrue: Er
    P s.Shadow.RotateWithShape
    Shadows = Done()
End Function

Function ShadowTypes() As String
    Dim ws As Worksheet, s As Shape, i As Long
    On Error Resume Next
    For i = 1 To 43
        If i Mod 11 = 1 Then Set s = One(ws)
        s.Shadow.Type = i
        If Err.Number <> 0 Then
            T i & " E" & Err.Number
            Err.Clear
        Else
            Shade s.Shadow
        End If
    Next
    ShadowTypes = Done()
End Function

Function Glows() As String
    Dim ws As Worksheet, s As Shape, i As Long
    On Error Resume Next
    Set s = One(ws)
    Q s.Glow, "Radius", "Transparency"
    Q s.Glow.Color, "RGB", "Type", "ObjectThemeColor"
    s.Glow.Radius = 8
    s.Glow.Color.RGB = RGB(255, 200, 0)
    s.Glow.Transparency = 0.6
    Q s.Glow, "Radius", "Transparency"
    Q s.Glow.Color, "RGB", "Type", "ObjectThemeColor"
    s.Glow.Color.ObjectThemeColor = msoThemeColorAccent3
    Q s.Glow.Color, "RGB", "Type", "ObjectThemeColor"
    s.Glow.Radius = 0
    Q s.Glow, "Radius", "Transparency"
    s.Glow.Radius = -1: Er
    s.Glow.Radius = 500: Er
    P s.Glow.Radius
    Q s.SoftEdge, "Type", "Radius"
    For i = 0 To 7
        s.SoftEdge.Type = i
        If Err.Number <> 0 Then
            T i & " E" & Err.Number
            Err.Clear
        Else
            Q s.SoftEdge, "Type", "Radius"
        End If
    Next
    s.SoftEdge.Radius = 7
    Q s.SoftEdge, "Type", "Radius"
    s.SoftEdge.Radius = 5
    Q s.SoftEdge, "Type", "Radius"
    Glows = Done()
End Function

Function Reflections() As String
    Dim ws As Worksheet, s As Shape, i As Long
    On Error Resume Next
    Set s = One(ws)
    Q s.Reflection, "Type", "Transparency", "Size", "Offset", "Blur"
    For i = 0 To 10
        s.Reflection.Type = i
        If Err.Number <> 0 Then
            T i & " E" & Err.Number
            Err.Clear
        Else
            Q s.Reflection, "Type", "Transparency", "Size", "Offset", "Blur"
        End If
    Next
    s.Reflection.Transparency = 0.25
    s.Reflection.Size = 40
    s.Reflection.Offset = 3
    s.Reflection.Blur = 2
    Q s.Reflection, "Type", "Transparency", "Size", "Offset", "Blur"
    s.Reflection.Type = 0
    Q s.Reflection, "Type", "Transparency", "Size", "Offset", "Blur"
    Reflections = Done()
End Function

Private Sub Deep(s As Object)
    Q s, "Visible", "Depth", "RotationX", "RotationY", "RotationZ", "Perspective", "FieldOfView", "Z", "PresetCamera", "PresetLighting", "LightAngle", "PresetMaterial"
    Q s, "BevelTopType", "BevelTopInset", "BevelTopDepth", "BevelBottomType", "BevelBottomInset", "BevelBottomDepth", "ContourWidth", "ExtrusionColorType", "ProjectText"
    Q s, "PresetThreeDFormat", "PresetExtrusionDirection", "PresetLightingDirection", "PresetLightingSoftness"
    Q s.ContourColor, "RGB", "Type"
    Q s.ExtrusionColor, "RGB", "Type"
End Sub

Function Depths() As String
    Dim ws As Worksheet, s As Shape, i As Long
    On Error Resume Next
    Set s = One(ws)
    Deep s.ThreeD
    s.ThreeD.BevelTopType = msoBevelCircle
    Deep s.ThreeD
    s.ThreeD.BevelTopInset = 10
    s.ThreeD.BevelTopDepth = 5
    Deep s.ThreeD
    s.ThreeD.Depth = 30
    Deep s.ThreeD
    s.ThreeD.RotationX = 20
    s.ThreeD.RotationY = -30
    s.ThreeD.RotationZ = 10
    Deep s.ThreeD
    s.ThreeD.ExtrusionColor.RGB = RGB(1, 2, 3)
    s.ThreeD.ContourWidth = 2
    s.ThreeD.ContourColor.RGB = RGB(3, 2, 1)
    s.ThreeD.PresetMaterial = msoMaterialMetal2
    s.ThreeD.PresetLighting = msoLightRigSoft
    s.ThreeD.LightAngle = 40
    s.ThreeD.Z = 12
    Deep s.ThreeD
    s.ThreeD.IncrementRotationX 5
    s.ThreeD.IncrementRotationY 5
    s.ThreeD.IncrementRotationZ 5
    Ps s.ThreeD.RotationX, s.ThreeD.RotationY, s.ThreeD.RotationZ
    s.ThreeD.IncrementRotationHorizontal 10
    s.ThreeD.IncrementRotationVertical 10
    Ps s.ThreeD.RotationX, s.ThreeD.RotationY, s.ThreeD.RotationZ
    s.ThreeD.ResetRotation
    Ps s.ThreeD.RotationX, s.ThreeD.RotationY, s.ThreeD.RotationZ
    s.ThreeD.Visible = msoFalse
    Deep s.ThreeD
    s.ThreeD.Visible = msoTrue
    Deep s.ThreeD
    Depths = Done()
End Function

Function Cameras() As String
    Dim ws As Worksheet, s As Shape, i As Long
    On Error Resume Next
    Set s = One(ws)
    For i = 1 To 62
        s.ThreeD.SetPresetCamera i
        If Err.Number <> 0 Then
            T i & " E" & Err.Number
            Err.Clear
        Else
            Q s.ThreeD, "PresetCamera", "RotationX", "RotationY", "RotationZ", "Perspective", "FieldOfView"
        End If
    Next
    Cameras = Done()
End Function

Function Bevels() As String
    Dim ws As Worksheet, s As Shape, i As Long
    On Error Resume Next
    Set s = One(ws)
    For i = 1 To 13
        s.ThreeD.BevelTopType = i
        If Err.Number <> 0 Then
            T i & " E" & Err.Number
            Err.Clear
        Else
            Q s.ThreeD, "BevelTopType", "BevelTopInset", "BevelTopDepth", "Visible"
        End If
    Next
    For i = 1 To 15
        s.ThreeD.PresetMaterial = i
        If Err.Number <> 0 Then
            T i & " E" & Err.Number
            Err.Clear
        Else
            P s.ThreeD.PresetMaterial
        End If
    Next
    For i = 1 To 27
        s.ThreeD.PresetLighting = i
        If Err.Number <> 0 Then
            T i & " E" & Err.Number
            Err.Clear
        Else
            Q s.ThreeD, "PresetLighting", "LightAngle", "PresetLightingDirection", "PresetLightingSoftness"
        End If
    Next
    For i = 1 To 20
        s.ThreeD.SetThreeDFormat i
        If Err.Number <> 0 Then
            T i & " E" & Err.Number
            Err.Clear
        Else
            Q s.ThreeD, "PresetThreeDFormat", "Visible", "Depth", "RotationX", "RotationY", "Perspective", "PresetCamera"
        End If
    Next
    For i = 1 To 9
        s.ThreeD.SetExtrusionDirection i
        If Err.Number <> 0 Then
            T i & " E" & Err.Number
            Err.Clear
        Else
            Q s.ThreeD, "PresetExtrusionDirection", "Visible", "Depth", "RotationX", "RotationY", "Perspective", "PresetCamera"
        End If
    Next
    Bevels = Done()
End Function

Function ShapeStyles() As String
    Dim ws As Worksheet, s As Shape, i As Long
    On Error Resume Next
    Set s = One(ws)
    For i = 1 To 77
        s.ShapeStyle = i
        If Err.Number <> 0 Then
            T i & " E" & Err.Number
            Err.Clear
        Else
            Ps s.ShapeStyle, s.Fill.Type, s.Fill.Visible, s.Fill.ForeColor.RGB, s.Fill.ForeColor.ObjectThemeColor, s.Line.Visible, s.Line.ForeColor.RGB, s.Line.Weight, s.Shadow.Visible, s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB
        End If
    Next
    For i = 1 To 12
        s.BackgroundStyle = i
        If Err.Number <> 0 Then
            T i & " E" & Err.Number
            Err.Clear
        Else
            Ps s.BackgroundStyle, s.Fill.Type, s.Fill.ForeColor.RGB
        End If
    Next
    ShapeStyles = Done()
End Function
