' Lines that hang on shapes, outlines drawn point by point, callouts and WordArt.
Option Explicit

Private Function Nodes(x As Object) As String
    Dim i As Long, r As String, v As Variant
    r = x.Nodes.Count & ":"
    For i = 1 To x.Nodes.Count
        v = x.Nodes(i).Points
        r = r & " (" & Round(v(1, 1), 1) & ";" & Round(v(1, 2), 1) & ";" & x.Nodes(i).SegmentType & ";" & x.Nodes(i).EditingType & ")"
    Next
    Nodes = r
End Function

Function Connected() As String
    Dim ws As Worksheet, a As Shape, b As Shape, x As Shape, i As Long, k As Long
    On Error Resume Next
    Set ws = Fresh
    Set a = ws.Shapes.AddShape(1, 50, 50, 60, 30)
    Set b = ws.Shapes.AddShape(9, 200, 120, 60, 40)
    For i = 1 To 3
        Set x = ws.Shapes.AddConnector(i, 0, 0, 10, 10)
        Ps x.Name, x.ConnectorFormat.Type, x.ConnectorFormat.BeginConnected, x.ConnectorFormat.EndConnected
        x.ConnectorFormat.BeginConnect a, 4: Er
        x.ConnectorFormat.EndConnect b, 3: Er
        Ps x.Left, x.Top, x.Width, x.Height, x.HorizontalFlip, x.VerticalFlip, x.Rotation
        Ps x.ConnectorFormat.BeginConnected, x.ConnectorFormat.BeginConnectedShape.Name, x.ConnectorFormat.BeginConnectionSite, x.ConnectorFormat.EndConnectedShape.Name, x.ConnectorFormat.EndConnectionSite
    Next
    For k = 1 To 4
        For i = 1 To 7 Step 2
            Set x = ws.Shapes.AddConnector(2, 0, 0, 10, 10)
            x.ConnectorFormat.BeginConnect a, k: x.ConnectorFormat.EndConnect b, i
            Ps k, i, x.Left, x.Top, x.Width, x.Height, x.HorizontalFlip, x.VerticalFlip, x.Rotation, x.Adjustments.Count
        Next
    Next
    x.ConnectorFormat.BeginConnect a, 9: Er
    x.ConnectorFormat.BeginDisconnect: P x.ConnectorFormat.BeginConnected
    P x.ConnectorFormat.BeginConnectedShape.Name: Er
    P x.ConnectorFormat.BeginConnectionSite: Er
    x.ConnectorFormat.Type = 3: Ps x.ConnectorFormat.Type, x.Name
    Set x = ws.Shapes.AddConnector(1, 0, 0, 10, 10)
    x.ConnectorFormat.BeginConnect a, 1: x.ConnectorFormat.EndConnect b, 1
    x.RerouteConnections: Er
    Ps x.ConnectorFormat.BeginConnectionSite, x.ConnectorFormat.EndConnectionSite, x.Left, x.Top, x.Width, x.Height
    a.Left = 10
    Ps x.Left, x.Top, x.Width, x.Height
    a.RerouteConnections: Er
    Connected = Done()
End Function

Function Drawn() As String
    Dim ws As Worksheet, f As FreeformBuilder, x As Shape
    On Error Resume Next
    Set ws = Fresh
    Set f = ws.Shapes.BuildFreeform(msoEditingAuto, 300, 300)
    P TypeName(f)
    f.AddNodes msoSegmentLine, msoEditingAuto, 360, 300: Er
    f.AddNodes msoSegmentLine, msoEditingAuto, 360, 350: Er
    f.AddNodes msoSegmentCurve, msoEditingCorner, 340, 380, 320, 380, 300, 350: Er
    f.AddNodes msoSegmentCurve, msoEditingAuto, 280, 330: Er
    f.AddNodes msoSegmentLine, msoEditingAuto, 300, 300: Er
    Set x = f.ConvertToShape: Er
    Ps x.Type, x.AutoShapeType, x.Name, x.Left, x.Top, x.Width, x.Height
    T Nodes(x)
    Set f = ws.Shapes.BuildFreeform(msoEditingCorner, 400, 300)
    f.AddNodes 0, 0, 460, 300: f.AddNodes 0, 0, 440, 340
    Set x = f.ConvertToShape: Ps x.Name, x.ShapeStyle, x.Fill.Visible
    T Nodes(x)
    Set f = ws.Shapes.BuildFreeform(1, 400, 400)
    f.AddNodes 0, 0, 460, 400: f.AddNodes 0, 0, 440, 440: f.AddNodes 0, 0, 400, 400
    Set x = f.ConvertToShape
    x.Nodes.SetPosition 2, 480, 390: Er
    T Nodes(x)
    Ps x.Left, x.Top, x.Width, x.Height
    x.Nodes.Insert 2, 0, 0, 470, 430: Er
    T Nodes(x)
    x.Nodes.SetSegmentType 2, 1: Er
    T Nodes(x)
    x.Nodes.Delete 2: Er
    P x.Nodes.Count
    P x.Nodes(99).SegmentType: Er
    P UBound(x.Vertices, 1): Er
    Set x = ws.Shapes.AddShape(1, 10, 10, 50, 50)
    P x.Nodes.Count
    x.Nodes.SetPosition 1, 5, 5: Er
    P x.Nodes(1).SegmentType: Er
    Drawn = Done()
End Function

Function Lines1() As String
    Dim ws As Worksheet, x As Shape, pts(1 To 4, 1 To 2) As Single
    On Error Resume Next
    Set ws = Fresh
    pts(1, 1) = 500: pts(1, 2) = 300: pts(2, 1) = 560: pts(2, 2) = 300: pts(3, 1) = 560: pts(3, 2) = 340: pts(4, 1) = 500: pts(4, 2) = 340
    Set x = ws.Shapes.AddPolyline(pts): Er
    Ps x.Name, x.Type, x.Left, x.Top, x.Width, x.Height, x.Fill.Visible
    T Nodes(x)
    Set x = ws.Shapes.AddCurve(pts): Er
    Ps x.Name, x.Type, x.Left, x.Top, x.Width, x.Height, x.Fill.Visible
    T Nodes(x)
    pts(4, 1) = 500: pts(4, 2) = 300
    Set x = ws.Shapes.AddPolyline(pts): Er
    Ps x.Name, x.Type, x.Left, x.Top, x.Width, x.Height, x.Fill.Visible
    T Nodes(x)
    Lines1 = Done()
End Function

Function Callouts() As String
    Dim ws As Worksheet, x As Shape, i As Long
    On Error Resume Next
    Set ws = Fresh
    For i = 1 To 4
        Set x = ws.Shapes.AddCallout(i, 600, 300 + 50 * i, 80, 30): Er
        Ps x.Name, x.Type, x.AutoShapeType, x.Adjustments.Count
        Q x.Callout, "Type", "Accent", "Border", "Angle", "AutoAttach", "AutoLength", "Drop", "DropType", "Gap", "Length"
    Next
    x.Callout.Border = msoTrue: Er: Ps x.Callout.Border, x.AutoShapeType
    x.Callout.Accent = msoTrue: Er: Ps x.Callout.Accent, x.AutoShapeType
    x.Callout.Type = 2: Er: Ps x.Callout.Type, x.AutoShapeType
    x.Callout.Gap = 10: Er: P x.Callout.Gap
    x.Callout.CustomDrop 9: Er: Ps x.Callout.Drop, x.Callout.DropType
    Set x = ws.Shapes.AddShape(109, 10, 10, 80, 40)
    Q x.Callout, "Type", "Accent", "Border"
    Callouts = Done()
End Function

Function WordArt() As String
    Dim ws As Worksheet, x As Shape
    On Error Resume Next
    Set ws = Fresh
    Set x = ws.Shapes.AddTextEffect(msoTextEffect1, "Word Art", "Arial", 20, msoFalse, msoFalse, 60, 100): Er
    Ps x.Name, x.Type, x.AutoShapeType, x.Left, x.Top, x.ShapeStyle, x.Fill.Visible
    Q x.TextEffect, "Text", "FontName", "FontSize", "FontBold", "FontItalic", "Alignment", "KernedPairs", "NormalizedHeight", "PresetShape", "PresetTextEffect", "RotatedChars", "Tracking"
    x.TextEffect.Text = "Changed": P x.TextFrame2.TextRange.Text
    x.TextEffect.FontBold = msoTrue: P x.TextFrame2.TextRange.Font.Bold
    x.TextEffect.FontItalic = msoTrue: P x.TextFrame2.TextRange.Font.Italic
    x.TextEffect.FontSize = 30: P x.TextFrame2.TextRange.Font.Size
    x.TextEffect.FontName = "Verdana": P x.TextFrame2.TextRange.Font.Name
    x.TextEffect.Alignment = msoTextEffectAlignmentLeft: Er: Ps x.TextEffect.Alignment, x.TextFrame2.TextRange.ParagraphFormat.Alignment
    x.TextEffect.PresetShape = 5: Er: Ps x.TextEffect.PresetShape, x.TextFrame2.WarpFormat
    x.TextEffect.Tracking = 1.5: Er: Ps x.TextEffect.Tracking, x.TextFrame2.TextRange.Font.Spacing
    Set x = ws.Shapes.AddShape(1, 10, 10, 80, 40)
    x.TextFrame2.TextRange.Text = "abc"
    Q x.TextEffect, "Text", "FontName", "FontSize", "FontBold", "FontItalic", "Alignment", "PresetShape", "PresetTextEffect"
    WordArt = Done()
End Function
