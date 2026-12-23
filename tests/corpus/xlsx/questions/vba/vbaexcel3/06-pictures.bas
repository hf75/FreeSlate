' Pictures from files: AddPicture, Pictures.Insert, PictureFormat.
Option Explicit

' Writes a bitmap of 24 bits a pixel, 96 pixels an inch, and gives its path.
Private Function Painted(name As String, w As Long, h As Long) As String
    Dim f As Integer, row As Long, size As Long, b() As Byte, i As Long
    Painted = Environ("TEMP") & "\" & name
    row = ((w * 3 + 3) \ 4) * 4
    size = 54 + row * h
    ReDim b(0 To size - 1)
    b(0) = 66: b(1) = 77: b(2) = size And 255: b(3) = size \ 256
    b(10) = 54: b(14) = 40: b(18) = w: b(22) = h: b(26) = 1: b(28) = 24
    b(38) = 196: b(39) = 14: b(42) = 196: b(43) = 14
    For i = 54 To size - 1
        b(i) = (i * 7) And 255
    Next
    f = FreeFile
    Open Painted For Binary As #f
    Put #f, , b
    Close #f
End Function

Function Added() As String
    Dim ws As Worksheet, s As Shape, path As String
    On Error Resume Next
    Set ws = Fresh
    path = Painted("one.bmp", 80, 40)
    Set s = ws.Shapes.AddPicture(path, msoFalse, msoTrue, 10, 20, 100, 60): Er
    Q s, "Name", "Type", "AutoShapeType", "Left", "Top", "Width", "Height", "LockAspectRatio", "AlternativeText", "ShapeStyle", "ID", "Placement", "ConnectionSiteCount"
    Q s, "Rotation", "Connector", "HasChart", "Vertices", "TextEffect", "Title", "Decorative", "BlackWhiteMode"
    Set s = ws.Shapes.AddPicture(path, msoFalse, msoTrue, 120, 20, -1, -1): Er
    Ps s.Name, s.Left, s.Top, s.Width, s.Height
    Set s = ws.Shapes.AddPicture(path, msoFalse, msoTrue, 120, 80, 30, -1): Er
    Ps s.Name, s.Left, s.Top, s.Width, s.Height
    Set s = ws.Shapes.AddPicture(path, msoFalse, msoTrue, 120, 120, -1, 100): Er
    Ps s.Name, s.Left, s.Top, s.Width, s.Height
    Set s = ws.Shapes.AddPicture(path, msoTrue, msoTrue, 220, 120, 50, 25): Er
    Ps s.Name, s.Type, s.Width, s.Height
    Set s = ws.Shapes.AddPicture2(path, msoFalse, msoTrue, 220, 20, 50, 25, msoPictureCompressFalse): Er
    Ps s.Name, s.Type, s.Width, s.Height
    Set s = ws.Shapes.AddPicture(Environ("TEMP") & "\none.png", msoFalse, msoTrue, 1, 1, 5, 5): Er
    P ws.Shapes.Count
    P TypeName(ws.Shapes(1).DrawingObject)
    ws.Shapes(1).Select
    P TypeName(Selection)
    Added = Done()
End Function

Function Sized() As String
    Dim ws As Worksheet, s As Shape, path As String
    On Error Resume Next
    Set ws = Fresh
    path = Painted("two.bmp", 80, 40)
    Set s = ws.Shapes.AddPicture(path, msoFalse, msoTrue, 10, 20, 120, 60)
    s.Width = 60: Ps s.Width, s.Height
    s.LockAspectRatio = msoFalse
    s.Width = 90: Ps s.Width, s.Height
    s.ScaleHeight 1, msoTrue: Er: Ps s.Left, s.Top, s.Width, s.Height
    s.ScaleWidth 1, msoTrue: Er: Ps s.Left, s.Top, s.Width, s.Height
    s.ScaleHeight 2, msoTrue, msoScaleFromBottomRight: Er: Ps s.Left, s.Top, s.Width, s.Height
    s.LockAspectRatio = msoTrue
    s.ScaleWidth 0.5, msoTrue: Er: Ps s.Left, s.Top, s.Width, s.Height
    s.ScaleHeight 3, msoFalse: Er: Ps s.Left, s.Top, s.Width, s.Height
    Sized = Done()
End Function

Function Formatted() As String
    Dim ws As Worksheet, s As Shape, path As String
    On Error Resume Next
    Set ws = Fresh
    path = Painted("three.bmp", 80, 40)
    Set s = ws.Shapes.AddPicture(path, msoFalse, msoTrue, 10, 20, 120, 60)
    Q s.PictureFormat, "Brightness", "Contrast", "ColorType", "CropLeft", "CropTop", "CropRight", "CropBottom", "TransparencyColor", "TransparentBackground"
    s.PictureFormat.Brightness = 0.7: P s.PictureFormat.Brightness
    s.PictureFormat.Contrast = 0.3: P s.PictureFormat.Contrast
    s.PictureFormat.IncrementBrightness 0.1: P s.PictureFormat.Brightness
    s.PictureFormat.IncrementContrast -0.1: P s.PictureFormat.Contrast
    s.PictureFormat.Brightness = 1.5: Er: P s.PictureFormat.Brightness
    s.PictureFormat.ColorType = msoPictureGrayscale: Er: P s.PictureFormat.ColorType
    s.PictureFormat.ColorType = msoPictureBlackAndWhite: Er: P s.PictureFormat.ColorType
    s.PictureFormat.ColorType = msoPictureWatermark: Er: P s.PictureFormat.ColorType
    Ps s.PictureFormat.Brightness, s.PictureFormat.Contrast
    s.PictureFormat.ColorType = msoPictureAutomatic: Er: P s.PictureFormat.ColorType
    Ps s.PictureFormat.Brightness, s.PictureFormat.Contrast
    s.PictureFormat.TransparencyColor = RGB(1, 2, 3): Er: P s.PictureFormat.TransparencyColor
    P s.PictureFormat.TransparentBackground
    s.PictureFormat.TransparentBackground = msoTrue: Er: P s.PictureFormat.TransparentBackground
    s.PictureFormat.TransparentBackground = msoFalse: Er: P s.PictureFormat.TransparentBackground
    s.PictureFormat.CropLeft = 12: Er
    Ps s.PictureFormat.CropLeft, s.Left, s.Top, s.Width, s.Height
    s.PictureFormat.CropBottom = 6: Er
    Ps s.PictureFormat.CropBottom, s.Left, s.Top, s.Width, s.Height
    s.PictureFormat.CropRight = -10: Er
    Ps s.PictureFormat.CropRight, s.Left, s.Top, s.Width, s.Height
    s.PictureFormat.CropLeft = 0: Er
    Ps s.PictureFormat.CropLeft, s.Left, s.Top, s.Width, s.Height
    Q s.PictureFormat.Crop, "PictureOffsetX", "PictureOffsetY", "PictureWidth", "PictureHeight", "ShapeLeft", "ShapeTop", "ShapeWidth", "ShapeHeight"
    s.Line.Visible = msoTrue: s.Line.Weight = 2
    Ps s.Line.Visible, s.Line.Weight, s.Fill.Visible
    s.AutoShapeType = msoShapeOval: Er: Ps s.AutoShapeType, s.Name, s.Type
    Formatted = Done()
End Function

Function Inserted() As String
    Dim ws As Worksheet, p1 As Object, path As String
    On Error Resume Next
    Set ws = Fresh
    path = Painted("four.bmp", 80, 40)
    ws.Range("C5").Select
    Set p1 = ws.Pictures.Insert(path): Er
    Q p1, "Name", "Left", "Top", "Width", "Height", "Index", "Placement", "Locked", "PrintObject", "Visible", "Enabled", "ZOrder", "OnAction", "Formula", "Shadow", "TopLeftCell", "BottomRightCell"
    P TypeName(p1)
    P TypeName(p1.Parent)
    P p1.ShapeRange.LockAspectRatio
    With ws.Pictures.Insert(path)
        .Left = 200
        .Top = 100
        .Width = 40
        Ps .Left, .Top, .Width, .Height
        .ShapeRange.LockAspectRatio = msoFalse
        .Height = 40
        Ps .Left, .Top, .Width, .Height
        .Placement = xlMoveAndSize
        .PrintObject = False
        Ps .Placement, .PrintObject, .Name
        .Name = "Logo"
    End With
    P ws.Pictures.Count
    P TypeName(ws.Pictures)
    P ws.Pictures(1).Name
    P ws.Pictures("Logo").Left
    P ws.Pictures("Picture 1").Name: Er
    P ws.Pictures("nothing").Name: Er
    P ws.Pictures(7).Name: Er
    P ws.DrawingObjects.Count
    P ws.Shapes("Logo").Type
    ws.Pictures.Insert Environ("TEMP") & "\none.png": Er
    ws.Pictures(1).Select
    P TypeName(Selection)
    ws.Pictures("Logo").Delete
    P ws.Pictures.Count
    ws.Pictures.Delete
    P ws.Shapes.Count
    Inserted = Done()
End Function
