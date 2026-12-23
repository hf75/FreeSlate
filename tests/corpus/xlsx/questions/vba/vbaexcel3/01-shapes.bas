' Shapes made, named, counted, found and placed.
Option Explicit

Function Made() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set ws = Fresh
    P ws.Shapes.Count
    Set s = ws.Shapes.AddShape(msoShapeRectangle, 10, 20, 100, 50)
    Q s, "Name", "Type", "AutoShapeType", "Left", "Top", "Width", "Height", "ID", "ZOrderPosition"
    Set s = ws.Shapes.AddShape(msoShapeOval, 150, 20, 60, 60)
    Q s, "Name", "Type", "AutoShapeType", "Left", "Top", "Width", "Height", "ID", "ZOrderPosition"
    Set s = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, 250, 20, 80, 30)
    Q s, "Name", "Type", "AutoShapeType", "Left", "Top", "Width", "Height", "ID", "ZOrderPosition"
    Set s = ws.Shapes.AddLine(10, 100, 200, 60)
    Q s, "Name", "Type", "AutoShapeType", "Left", "Top", "Width", "Height", "ID", "ZOrderPosition"
    Set s = ws.Shapes.AddConnector(msoConnectorElbow, 200, 200, 100, 100)
    Q s, "Name", "Type", "AutoShapeType", "Left", "Top", "Width", "Height", "ID", "ZOrderPosition"
    Set s = ws.Shapes.AddLabel(msoTextOrientationHorizontal, 250, 100, 80, 30)
    Q s, "Name", "Type", "AutoShapeType", "Left", "Top", "Width", "Height", "ID", "ZOrderPosition"
    P ws.Shapes.Count
    Made = Done()
End Function

Function Names() As String
    Dim ws As Worksheet, s As Shape, i As Long
    On Error Resume Next
    Set ws = Fresh
    For i = 1 To 12
        ws.Shapes.AddShape Choose(i, 1, 5, 9, 7, 33, 92, 13, 21, 105, 61, 183, 179), i * 10, i * 10, 40, 30
    Next
    For i = 1 To ws.Shapes.Count
        P ws.Shapes(i).Name
    Next
    P ws.Shapes("Rectangle 1").ID: Er
    P ws.Shapes("Rechteck 1").ID: Er
    P ws.Shapes("rectangle 1").ID: Er
    P ws.Shapes("Nothing").ID: Er
    P ws.Shapes(0).Name: Er
    P ws.Shapes(99).Name: Er
    ws.Shapes(1).Name = "Mine"
    P ws.Shapes("Mine").Name: Er
    P ws.Shapes("MINE").Name: Er
    ws.Shapes(2).Name = "Mine"
    P ws.Shapes(2).Name
    P ws.Shapes("Mine").ID
    ws.Shapes(3).Name = "Rechteck 77"
    P ws.Shapes(3).Name
    P ws.Shapes("Rectangle 77").ID: Er
    ws.Shapes(4).Name = "Rechteck"
    P ws.Shapes(4).Name
    ws.Shapes(4).Name = "Ellipse 5 a"
    P ws.Shapes(4).Name
    ws.Shapes(4).Name = "Oval 8"
    P ws.Shapes(4).Name
    P ws.Shapes("Ellipse 8").ID: Er
    ws.Shapes(4).Name = ""
    P ws.Shapes(4).Name
    ws.Shapes(2).Delete
    ws.Shapes(2).Delete
    P ws.Shapes.Count
    P ws.Shapes.AddShape(1, 1, 1, 5, 5).Name
    Names = Done()
End Function

Function Collection() As String
    Dim ws As Worksheet, s As Shape, i As Long, o As Object
    On Error Resume Next
    Set ws = Fresh
    ws.Shapes.AddShape 1, 10, 10, 50, 20
    ws.Shapes.AddShape 9, 70, 10, 50, 20
    ws.Shapes.AddTextbox 1, 130, 10, 50, 20
    For Each s In ws.Shapes
        P s.Name
    Next
    P TypeName(ws.Shapes)
    P TypeName(ws.Shapes.Parent)
    P TypeName(ws.Shapes(1).Parent)
    P ws.Shapes(1).Parent.Name
    P TypeName(ws.Shapes.Item(2))
    P ws.Shapes.Item(2).Name
    P ws.Shapes.Item("TextBox 3").Name
    Set o = ws.Shapes(1)
    P o Is ws.Shapes(1)
    P ws.Shapes(1) Is ws.Shapes("Rectangle 1")
    P ws.Shapes(CDbl(2)).Name
    P ws.Shapes("2").Name: Er
    P ws.Shapes.Range(1).Count
    P ws.Shapes.Range(Array(1, 3)).Count
    P ws.Shapes.Range(Array("Oval 2", "TextBox 3")).Item(1).Name
    P ws.Shapes.Range(Array(1, 9)).Count: Er
    P ActiveSheet.Shapes.Count
    For Each s In ws.Shapes
        s.Delete
    Next
    P ws.Shapes.Count
    Collection = Done()
End Function

Function Places() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set ws = Fresh
    Set s = ws.Shapes.AddShape(1, 10.3, 20.7, 100.55, 50.25)
    Ps s.Left, s.Top, s.Width, s.Height
    Ps s.TopLeftCell, s.BottomRightCell
    s.Left = 100: s.Top = 200
    Ps s.Left, s.Top, s.Width, s.Height
    Ps s.TopLeftCell, s.BottomRightCell
    s.Width = 33.3
    s.Height = 77.7
    Ps s.Left, s.Top, s.Width, s.Height
    s.Left = -5
    Ps s.Left, s.Width
    s.Top = -20
    Ps s.Top, s.Height
    s.Width = -10
    Ps s.Left, s.Width
    s.Width = 0
    Ps s.Left, s.Width
    s.Width = 60
    s.IncrementLeft 25
    s.IncrementTop 12.5
    Ps s.Left, s.Top
    s.IncrementLeft -500
    Ps s.Left, s.Top
    s.Left = ws.Range("C4").Left
    s.Top = ws.Range("C4").Top
    s.Width = ws.Range("C4:E4").Width
    s.Height = ws.Range("C4:C8").Height
    Ps s.Left, s.Top, s.Width, s.Height
    Ps s.TopLeftCell, s.BottomRightCell
    s.LockAspectRatio = msoTrue
    s.Width = s.Width * 2
    Ps s.Width, s.Height
    s.Height = 30
    Ps s.Width, s.Height
    s.ScaleWidth 0.5, msoFalse
    Ps s.Left, s.Width, s.Height
    s.LockAspectRatio = msoFalse
    s.ScaleHeight 2, msoFalse, msoScaleFromMiddle
    Ps s.Top, s.Width, s.Height
    s.ScaleHeight 0.5, msoFalse, msoScaleFromBottomRight
    Ps s.Top, s.Width, s.Height
    s.ScaleHeight 0.5, msoTrue
    Er
    Ps s.Top, s.Width, s.Height
    Places = Done()
End Function

Function Turning() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set ws = Fresh
    Set s = ws.Shapes.AddShape(33, 100, 100, 80, 40)
    s.Rotation = 30
    Ps s.Rotation, s.Left, s.Top, s.Width, s.Height
    s.Rotation = 90
    Ps s.Rotation, s.Left, s.Top, s.Width, s.Height
    Ps s.TopLeftCell, s.BottomRightCell
    s.IncrementRotation 300
    P s.Rotation
    s.Rotation = -45
    P s.Rotation
    s.Rotation = 725.5
    P s.Rotation
    s.Rotation = 0
    s.Flip msoFlipHorizontal
    Ps s.HorizontalFlip, s.VerticalFlip, s.Rotation
    s.Flip msoFlipVertical
    Ps s.HorizontalFlip, s.VerticalFlip, s.Rotation
    s.Flip msoFlipHorizontal
    Ps s.HorizontalFlip, s.VerticalFlip, s.Rotation
    s.Flip 7
    Er
    Set s = ws.Shapes.AddLine(100, 100, 50, 20)
    Ps s.HorizontalFlip, s.VerticalFlip, s.Left, s.Top, s.Width, s.Height
    Turning = Done()
End Function

Function Order() As String
    Dim ws As Worksheet, i As Long
    On Error Resume Next
    Set ws = Fresh
    For i = 1 To 5
        ws.Shapes.AddShape(1, i * 10, i * 10, 50, 50).Name = Chr(64 + i)
    Next
    T Lie(ws)
    ws.Shapes("B").ZOrder msoBringToFront
    T Lie(ws)
    ws.Shapes("E").ZOrder msoSendToBack
    T Lie(ws)
    ws.Shapes("A").ZOrder msoBringForward
    T Lie(ws)
    ws.Shapes("D").ZOrder msoSendBackward
    T Lie(ws)
    ws.Shapes("B").ZOrder msoBringForward
    T Lie(ws)
    ws.Shapes("C").ZOrder msoBringInFrontOfText
    Er
    T Lie(ws)
    P ws.Shapes("A").ZOrderPosition
    P ws.Shapes(1).Name
    Order = Done()
End Function

Private Function Lie(ws As Worksheet) As String
    Dim s As Shape
    For Each s In ws.Shapes
        Lie = Lie & s.Name & s.ZOrderPosition & " "
    Next
End Function

Function Deleted() As String
    Dim ws As Worksheet, s As Shape, r As Shape
    On Error Resume Next
    Set ws = Fresh
    Set s = ws.Shapes.AddShape(1, 10, 10, 50, 50)
    Set r = ws.Shapes.AddShape(1, 10, 10, 50, 50)
    s.Delete
    P ws.Shapes.Count
    P s.Name: Er
    s.Left = 5: Er
    s.Delete: Er
    P r.ZOrderPosition
    P r.Name
    Set s = ws.Shapes("Rectangle 2").Duplicate
    Q s, "Name", "Left", "Top", "Width", "Height", "ZOrderPosition"
    P TypeName(ws.Shapes(1).Duplicate)
    ws.Shapes(1).Name = "Own"
    P ws.Shapes(1).Duplicate.Name
    P ws.Shapes.Count
    Deleted = Done()
End Function

Function Wrong() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set ws = Fresh
    Set s = ws.Shapes.AddShape(0, 10, 10, 50, 50): Er
    Set s = ws.Shapes.AddShape(138, 10, 10, 50, 50): Er
    Set s = ws.Shapes.AddShape(1, -10, -10, 50, 50): Er
    Ps s.Left, s.Top, s.Width, s.Height
    Set s = ws.Shapes.AddShape(1, 10, 10, -50, 50): Er
    Ps s.Left, s.Top, s.Width, s.Height
    Set s = ws.Shapes.AddShape(1, 10, 10, 0, 0): Er
    Ps s.Left, s.Top, s.Width, s.Height
    Set s = ws.Shapes.AddLabel(99, 10, 10, 50, 50): Er
    P s.Name
    Set s = ws.Shapes.AddConnector(9, 10, 10, 50, 50): Er
    P s.Name
    P ws.Shapes(1).Foo: Er
    P ws.Shapes(1).Chart.Name: Er
    P ws.Shapes(1).GroupItems.Count: Er
    P ws.Shapes(1).ConnectorFormat.Type: Er
    P ws.Shapes(1).PictureFormat.Brightness: Er
    P ws.Shapes(1).ControlFormat.Value: Er
    P ws.Shapes(1).OLEFormat.progID: Er
    P ws.Shapes(1).LinkFormat.AutoUpdate: Er
    P ws.Shapes(1).SmartArt.Nodes.Count: Er
    P ws.Shapes(1).ParentGroup.Name: Er
    P ws.Shapes(1).FormControlType: Er
    P ws.Shapes(1).Callout.Type: Er
    P ws.Shapes(1).Nodes.Count: Er
    P ws.Shapes(1).Ungroup.Count: Er
    P ws.Shapes(1).Hyperlink.Address: Er
    P ws.Shapes(1).DrawingObject.Name: Er
    P TypeName(ws.Shapes(1).DrawingObject): Er
    P ws.Shapes(1).Vertices(1, 1): Er
    P ws.Shapes(1).Adjustments.Item(1): Er
    Wrong = Done()
End Function

Function About() As String
    Dim ws As Worksheet, i As Long, s As Shape
    On Error Resume Next
    Set ws = Fresh
    ws.Range("A1:C4").Value = 3
    ws.Shapes.AddShape 1, 10, 10, 50, 20
    ws.Shapes.AddTextbox 1, 10, 40, 50, 20
    ws.Shapes.AddLine 10, 70, 60, 90
    ws.Shapes.AddConnector 1, 10, 90, 60, 110
    ws.Shapes.AddConnector 2, 10, 120, 60, 140
    ws.Shapes.AddShape 5, 10, 150, 50, 20
    ws.Shapes.AddChart2 201, 51, 100, 10, 200, 120
    ws.Shapes.AddLabel 1, 10, 180, 50, 20
    For i = 1 To ws.Shapes.Count
        Set s = ws.Shapes(i)
        Q s, "Name", "Type", "AutoShapeType", "Visible", "LockAspectRatio", "Placement", "Locked", "OnAction", "AlternativeText", "Title"
        Q s, "Rotation", "HorizontalFlip", "VerticalFlip", "Connector", "ConnectionSiteCount", "Child", "HasChart", "HasSmartArt", "BlackWhiteMode"
        Q s, "ShapeStyle", "BackgroundStyle", "Decorative", "GraphicStyle", "Hyperlink", "ControlFormat", "Fill", "Line", "Shadow", "Glow", "SoftEdge", "Reflection"
        Q s, "ThreeD", "TextFrame", "TextFrame2", "TextEffect", "PictureFormat", "Adjustments", "Callout", "Nodes", "GroupItems", "ConnectorFormat", "OLEFormat", "LinkFormat"
        Q s, "Chart", "SmartArt", "ParentGroup", "FormControlType", "Vertices", "TopLeftCell", "BottomRightCell", "DrawingObject", "Model3D", "HasDiagram", "HasDiagramNode"
    Next
    About = Done()
End Function

Function Settings() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set ws = Fresh
    Set s = ws.Shapes.AddShape(1, 10, 10, 50, 20)
    s.Visible = False: P s.Visible
    s.Visible = True: P s.Visible
    s.Visible = msoFalse: P s.Visible
    s.Visible = msoCTrue: P s.Visible
    s.Visible = msoTriStateToggle: Er: P s.Visible
    s.Visible = 5: Er: P s.Visible
    s.Placement = xlFreeFloating: P s.Placement
    s.Placement = xlMove: P s.Placement
    s.Placement = xlMoveAndSize: P s.Placement
    s.Placement = 9: Er: P s.Placement
    s.Locked = False: P s.Locked
    s.AlternativeText = "What it is": P s.AlternativeText
    s.Title = "A title": P s.Title
    s.AlternativeText = "": P s.AlternativeText
    s.OnAction = "Act": P s.OnAction
    s.OnAction = "": P s.OnAction
    s.AutoShapeType = msoShapeOval: P s.AutoShapeType: P s.Name
    s.AutoShapeType = 500: Er: P s.AutoShapeType
    s.LockAspectRatio = True: P s.LockAspectRatio
    s.BlackWhiteMode = msoBlackWhiteGrayScale: Er: P s.BlackWhiteMode
    s.ShapeStyle = msoShapeStylePreset10: Er: P s.ShapeStyle
    s.Decorative = msoTrue: Er: P s.Decorative
    Settings = Done()
End Function

Function Adjusted() As String
    Dim ws As Worksheet, s As Shape, i As Long, k As Long
    On Error Resume Next
    Set ws = Fresh
    For k = 1 To 12
        Set s = ws.Shapes.AddShape(Choose(k, 5, 33, 13, 92, 105, 20, 109, 17, 25, 41, 10, 142), 10, 10, 80, 50)
        T s.Name & " " & s.Adjustments.Count
        For i = 1 To s.Adjustments.Count
            P s.Adjustments.Item(i)
        Next
    Next
    Set s = ws.Shapes.AddShape(5, 10, 10, 80, 50)
    s.Adjustments(1) = 0.4: P s.Adjustments(1)
    s.Adjustments.Item(1) = 3: P s.Adjustments(1)
    s.Adjustments.Item(1) = -1: P s.Adjustments(1)
    s.Adjustments.Item(2) = 1: Er
    P s.Adjustments(0): Er
    Set s = ws.Shapes.AddShape(25, 10, 10, 80, 50)
    s.Adjustments(1) = 30: P s.Adjustments(1)
    s.Adjustments(2) = 200: P s.Adjustments(2)
    s.Adjustments(2) = -200: P s.Adjustments(2)
    Adjusted = Done()
End Function
