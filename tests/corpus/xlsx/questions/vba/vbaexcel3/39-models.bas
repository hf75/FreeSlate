' 3D models: Shapes.Add3DModel and Shape.Model3D. The model is a box, 1 wide, 3 high, 0.5 deep, off the middle.

Private made As Long

' The path of the model's file.
Private Function Model() As String
    Dim h As String, b() As Byte, i As Long, f As Integer
    h = h & "676C544602000000D00500002C0300004A534F4E7B226173736574223A7B2276657273696F6E223A22322E30222C2267656E657261746F72223A2246726565536C617465227D2C22736365"
    h = h & "6E65223A302C227363656E6573223A5B7B226E6F646573223A5B305D7D5D2C226E6F646573223A5B7B226D657368223A307D5D2C226D6573686573223A5B7B227072696D69746976657322"
    h = h & "3A5B7B2261747472696275746573223A7B22504F534954494F4E223A302C224E4F524D414C223A317D2C22696E6469636573223A322C226D6174657269616C223A302C226D6F6465223A34"
    h = h & "7D5D7D5D2C226D6174657269616C73223A5B7B227062724D6574616C6C6963526F7567686E657373223A7B2262617365436F6C6F72466163746F72223A5B302E382C302E312C302E312C31"
    h = h & "5D2C226D6574616C6C6963466163746F72223A302C22726F7567686E657373466163746F72223A302E367D2C22646F75626C655369646564223A66616C73657D5D2C226163636573736F72"
    h = h & "73223A5B7B2262756666657256696577223A302C22636F6D706F6E656E7454797065223A353132362C22636F756E74223A32342C2274797065223A2256454333222C226D696E223A5B302C"
    h = h & "302C305D2C226D6178223A5B312C332C302E355D7D2C7B2262756666657256696577223A312C22636F6D706F6E656E7454797065223A353132362C22636F756E74223A32342C2274797065"
    h = h & "223A2256454333227D2C7B2262756666657256696577223A322C22636F6D706F6E656E7454797065223A353132332C22636F756E74223A33362C2274797065223A225343414C4152227D5D"
    h = h & "2C226275666665725669657773223A5B7B22627566666572223A302C22627974654F6666736574223A302C22627974654C656E677468223A3238382C22746172676574223A33343936327D"
    h = h & "2C7B22627566666572223A302C22627974654F6666736574223A3238382C22627974654C656E677468223A3238382C22746172676574223A33343936327D2C7B22627566666572223A302C"
    h = h & "22627974654F6666736574223A3537362C22627974654C656E677468223A37322C22746172676574223A33343936337D5D2C2262756666657273223A5B7B22627974654C656E677468223A"
    h = h & "3634387D5D7D208802000042494E000000803F00000000000000000000803F00004040000000000000803F000040400000003F0000803F000000000000003F000000000000000000000000"
    h = h & "00000000000000000000003F00000000000040400000003F00000000000040400000000000000000000040400000000000000000000040400000003F0000803F000040400000003F000080"
    h = h & "3F00004040000000000000000000000000000000000000803F00000000000000000000803F000000000000003F00000000000000000000003F00000000000000000000003F0000803F0000"
    h = h & "00000000003F0000803F000040400000003F00000000000040400000003F0000000000000000000000000000000000004040000000000000803F00004040000000000000803F0000000000"
    h = h & "0000000000803F00000000000000000000803F00000000000000000000803F00000000000000000000803F0000000000000000000080BF0000008000000080000080BF0000008000000080"
    h = h & "000080BF0000008000000080000080BF0000008000000080000000000000803F00000000000000000000803F00000000000000000000803F00000000000000000000803F00000000000000"
    h = h & "80000080BF0000008000000080000080BF0000008000000080000080BF0000008000000080000080BF0000008000000000000000000000803F00000000000000000000803F000000000000"
    h = h & "00000000803F00000000000000000000803F0000008000000080000080BF0000008000000080000080BF0000008000000080000080BF0000008000000080000080BF000001000200000002"
    h = h & "000300040005000600040006000700080009000A0008000A000B000C000D000E000C000E000F00100011001200100012001300140015001600140016001700"
    ReDim b(0 To Len(h) \ 2 - 1)
    For i = 0 To UBound(b)
        b(i) = CByte("&H" & Mid$(h, i * 2 + 1, 2))
    Next
    made = made + 1
    Model = Environ("TEMP") & "\freeslate-box" & CLng(Timer * 100) & made & ".glb"
    f = FreeFile
    Open Model For Binary As #f
    Put #f, , b
    Close #f
End Function

Private Function N(x As Variant) As String
    N = Format(x, "0.00")
End Function

' Where it stands and how large it is, how it is turned and seen.
Sub Tell(what As String, s As Shape)
    Dim m As Object
    Note
    Set m = s.Model3D
    T what & ": " & N(s.Left) & " " & N(s.Top) & " " & N(s.Width) & " " & N(s.Height) & " lock " & s.LockAspectRatio & " rot " & N(m.RotationX) & " " & N(m.RotationY) & " " & N(m.RotationZ) _
        & " eye " & N(m.CameraPositionX) & " " & N(m.CameraPositionY) & " " & N(m.CameraPositionZ) & " at " & N(m.LookAtPointX) & " " & N(m.LookAtPointY) & " " & N(m.LookAtPointZ) & " field " & N(m.FieldOfView) & " fit " & m.AutoFit
End Sub

Function Sized() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    Tell "width", ws.Shapes.Add3DModel(Model, msoFalse, msoTrue, 30, 40, 100)
    Sized = Done()
End Function

Function SizedToo() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    Tell "height", ws.Shapes.Add3DModel(Model, msoFalse, msoTrue, 30, 40, -1, 60)
    SizedToo = Done()
End Function

Function Asked() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set ws = Fresh
    Set s = ws.Shapes.Add3DModel(Model, msoFalse, msoTrue, 30, 40)
    Q s, "Type", "AutoShapeType", "AlternativeText", "Title", "ShapeStyle", "ConnectionSiteCount", "Connector", "HasChart", "HasTextFrame", "Child", "Placement", "Rotation", "HorizontalFlip", "OnAction", "Visible", "BlackWhiteMode"
    P TypeName(s.Model3D): Er
    P TypeName(s.Model3D.Parent): Er
    P s.Model3D.Creator: Er
    P s.Model3D.Application.Name: Er
    P s.Fill.Visible: Er
    P s.Line.Visible: Er
    P s.Shadow.Visible: Er
    P s.TopLeftCell: Er
    P s.BottomRightCell: Er
    P TypeName(s.DrawingObject): Er
    P s.Vertices: Er
    P s.Adjustments.Count: Er
    P s.Nodes.Count: Er
    P s.PictureFormat.CropLeft: Er
    Asked = Done()
End Function

Function Turning() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set ws = Fresh
    Set s = ws.Shapes.Add3DModel(Model, msoFalse, msoTrue, 100, 100)
    With s.Model3D
        .RotationX = 30: Tell "x 30", s
        .RotationY = -40: Tell "y -40", s
        .RotationZ = 400: Tell "z 400", s
        .RotationX = 0: Tell "x 0", s
        .IncrementRotationX 25: Tell "on by x 25", s
        .IncrementRotationY 70: Tell "on by y 70", s
        .IncrementRotationZ -100: Tell "on by z -100", s
        .IncrementRotationX 180: Tell "on by x 180", s
        .RotationX = 0: .RotationY = 90: .RotationZ = 0: Tell "y 90", s
        .IncrementRotationX 45: Tell "on by x 45", s
        .RotationY = 720.5: Tell "y 720.5", s
    End With
    Turning = Done()
End Function

Function Seeing() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set ws = Fresh
    Set s = ws.Shapes.Add3DModel(Model, msoFalse, msoTrue, 100, 100)
    With s.Model3D
        .RotationY = 20: Tell "y 20", s
        .CameraPositionX = 1: Tell "eye x 1", s
        .CameraPositionY = -0.5: Tell "eye y -0.5", s
        .CameraPositionZ = 4: Tell "eye z 4", s
        .LookAtPointY = 0.25: Tell "at y 0.25", s
        .FieldOfView = 60: Tell "field 60", s
        .RotationX = 50: Tell "x 50", s
        .IncrementRotationZ 10: Tell "on by z 10", s
        s.Width = 120: Tell "120 wide", s
        s.LockAspectRatio = msoTrue
        s.Height = 90: Tell "90 high", s
        .AutoFit = msoTrue: Tell "fits", s
        .AutoFit = msoTrue: Tell "still", s
        .AutoFit = msoFalse: Tell "fits no more", s
        .ResetModel: Tell "reset", s
        .ResetModel msoTrue: Tell "reset with its size", s
        .FieldOfView = 0: Er: Tell "field 0", s
        .FieldOfView = 170: Er: Tell "field 170", s
        .FieldOfView = 200: Er: Tell "field 200", s
    End With
    Seeing = Done()
End Function

Function Stretching() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set ws = Fresh
    Set s = ws.Shapes.Add3DModel(Model, msoFalse, msoTrue, 100, 100)
    s.Width = 100: Tell "100 wide", s
    s.Height = 150: Tell "150 high", s
    s.LockAspectRatio = msoFalse
    s.Width = 100: Tell "100 wide alone", s
    s.Height = 60: Tell "60 high alone", s
    s.Model3D.RotationX = 10: Tell "x 10", s
    s.ScaleWidth 2, msoFalse: Er: Tell "twice", s
    s.ScaleHeight 0.5, msoFalse, msoScaleFromMiddle: Er: Tell "half", s
    s.ScaleHeight 1, msoTrue: Er: Tell "as at first", s
    s.IncrementLeft 15: s.IncrementTop -5: Er: Tell "moved", s
    s.Rotation = 30: Er: P s.Rotation: Tell "turned flat", s
    s.IncrementRotation 10: Er: P s.Rotation
    s.Flip msoFlipHorizontal: Er: P s.HorizontalFlip: Tell "flipped", s
    Stretching = Done()
End Function

Function Several() As String
    Dim ws As Worksheet, s As Shape, u As Shape, r As ShapeRange, g As Shape
    On Error Resume Next
    Set ws = Fresh
    Set s = ws.Shapes.Add3DModel(Model, msoFalse, msoTrue, 10, 10): s.Name = "A"
    s.Model3D.RotationY = 30
    Set u = s.Duplicate: Er: u.Name = "B"
    P u.Type
    P N(u.Left - s.Left) & " " & N(u.Top - s.Top)
    u.Model3D.RotationX = 45
    Tell "first", s
    Tell "second", u
    Set r = ws.Shapes.Range(Array("A", "B"))
    P r.Type: Er
    P r.Model3D.RotationX: Er
    P r.Model3D.RotationY: Er
    r.Model3D.RotationZ = 5: Er
    Tell "first", s
    Tell "second", u
    Set g = r.Group: Er
    P g.Type: P g.GroupItems.Count: P g.GroupItems(1).Type
    Tell "in a group", g.GroupItems(1)
    g.GroupItems(2).Model3D.RotationX = 90: Er
    Tell "turned there", g.GroupItems(2)
    Ps N(g.Left), N(g.Top), N(g.Width), N(g.Height)
    P g.Model3D.RotationX: Er
    g.Ungroup: Er
    P ws.Shapes.Count
    ws.Copy After:=ws: Er
    P ActiveSheet.Shapes.Count: P ActiveSheet.Shapes(1).Type
    Tell "on the copy", ActiveSheet.Shapes(1)
    s.Delete: Er
    P ws.Shapes.Count
    P s.Model3D.RotationX: Er
    Several = Done()
End Function

Function Wrong() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set ws = Fresh
    Set s = ws.Shapes.AddShape(msoShapeRectangle, 10, 10, 50, 50)
    P TypeName(s.Model3D): Er
    P s.Model3D.RotationX: Er
    s.Model3D.RotationX = 5: Er
    P s.Model3D.AutoFit: Er
    s.Model3D.ResetModel: Er
    Set s = ws.Shapes.Add3DModel(Environ("TEMP") & "\freeslate-none.glb"): Er
    P ws.Shapes.Count
    Set s = ws.Shapes.Add3DModel(Model, msoFalse, msoFalse): Er
    P ws.Shapes.Count
    Wrong = Done()
End Function

Function Linked() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set ws = Fresh
    Set s = ws.Shapes.Add3DModel(Model, msoTrue, msoTrue, 200, 30, 90, 50): Er
    P s.Type: Er
    Tell "linked", s
    ws.Protect DrawingObjects:=True
    s.Model3D.RotationX = 5: Er
    P s.Model3D.RotationX: Er
    Linked = Done()
End Function
