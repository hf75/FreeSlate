' Several shapes at once: ShapeRange, groups, what is selected.
Option Explicit

Private Function Five() As Worksheet
    Dim i As Long
    Set Five = Fresh
    For i = 1 To 5
        Five.Shapes.AddShape Choose(i, 1, 9, 7, 5, 33), i * 60 - 50, i * 10, 40 + i, 30 - i
    Next
End Function

Private Sub Lie(ws As Worksheet)
    Dim s As Shape
    For Each s In ws.Shapes
        Ps s.Name, s.Left, s.Top, s.Width, s.Height
    Next
End Sub

Function Several() As String
    Dim ws As Worksheet, r As ShapeRange, s As Shape
    On Error Resume Next
    Set ws = Five
    Set r = ws.Shapes.Range(Array(1, 2, 3))
    P r.Count
    P TypeName(r)
    P TypeName(r.Parent)
    For Each s In r
        P s.Name
    Next
    P r(2).Name
    P r("Oval 2").Name: Er
    P r(9).Name: Er
    Q r, "Name", "Type", "AutoShapeType", "Left", "Top", "Width", "Height", "Rotation", "Visible", "LockAspectRatio", "ZOrderPosition", "ID", "HasChart", "Connector"
    r.Fill.ForeColor.RGB = RGB(1, 2, 3)
    P ws.Shapes(3).Fill.ForeColor.RGB
    P r.Fill.ForeColor.RGB
    ws.Shapes(2).Fill.ForeColor.RGB = 7
    P r.Fill.ForeColor.RGB: Er
    r.Line.Weight = 3
    P ws.Shapes(2).Line.Weight
    r.Left = 100
    r.Width = 50
    Lie ws
    r.IncrementTop 5
    r.IncrementRotation 10
    P ws.Shapes(2).Rotation
    r.Rotation = 0
    r.Name = "All": Er
    P ws.Shapes(1).Name
    P ws.Shapes(2).Name
    r.TextFrame2.TextRange.Text = "Same": Er
    P ws.Shapes(3).TextFrame2.TextRange.Text
    r.TextFrame.Characters.Text = "Other": Er
    P ws.Shapes(3).TextFrame2.TextRange.Text
    r.Visible = msoFalse
    P ws.Shapes(2).Visible
    r.Delete
    P ws.Shapes.Count
    Several = Done()
End Function

Function Aligned() As String
    Dim ws As Worksheet, r As ShapeRange, i As Long
    On Error Resume Next
    For i = 0 To 5
        Set ws = Five
        Set r = ws.Shapes.Range(Array(1, 2, 3, 4, 5))
        r.Align i, msoFalse
        Er
        Lie ws
    Next
    For i = 0 To 1
        Set ws = Five
        Set r = ws.Shapes.Range(Array(1, 2, 3, 4, 5))
        ws.Shapes(1).Left = 0
        r.Distribute i, msoFalse
        Er
        Lie ws
    Next
    r.Align 0, msoTrue: Er
    r.Distribute 0, msoTrue: Er
    ws.Shapes.Range(Array(1, 2)).Distribute 0, msoFalse: Er
    ws.Shapes.Range(1).Align 0, msoFalse: Er
    Aligned = Done()
End Function

Function Grouped() As String
    Dim ws As Worksheet, g As Shape, r As ShapeRange, s As Shape
    On Error Resume Next
    Set ws = Five
    Set g = ws.Shapes.Range(Array("Rectangle 1", "Oval 2", "Isosceles Triangle 3")).Group
    Q g, "Name", "Type", "AutoShapeType", "Left", "Top", "Width", "Height", "ZOrderPosition", "ID", "Rotation", "LockAspectRatio", "Child"
    P ws.Shapes.Count
    P g.GroupItems.Count
    P TypeName(g.GroupItems)
    For Each s In g.GroupItems
        Ps s.Name, s.Left, s.Top, s.Width, s.Height, s.ZOrderPosition, s.Child, s.ParentGroup.Name
    Next
    P g.GroupItems(2).Name
    P g.GroupItems("Oval 2").Name: Er
    P ws.Shapes("Oval 2").Name: Er
    For Each s In ws.Shapes
        P s.Name
    Next
    g.Left = 100
    g.Width = g.Width * 2
    For Each s In g.GroupItems
        Ps s.Name, s.Left, s.Top, s.Width, s.Height
    Next
    g.GroupItems(1).Left = 0
    Ps g.Left, g.Width
    g.Fill.ForeColor.RGB = RGB(5, 6, 7): Er
    P g.GroupItems(3).Fill.ForeColor.RGB
    P g.Fill.ForeColor.RGB: Er
    Set r = g.Ungroup
    P r.Count
    P ws.Shapes.Count
    For Each s In ws.Shapes
        P s.Name
    Next
    P ws.Shapes.Range(Array(1, 2)).Group.Name
    P ws.Shapes.Range(1).Group.Name: Er
    P ws.Shapes.Range(Array(1, 2)).Regroup.Name: Er
    ws.Shapes.Range(Array(1, 4)).Select
    P Selection.ShapeRange.Group.Name: Er
    P ws.Shapes.Count
    Grouped = Done()
End Function

Function Selected() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set ws = Five
    ws.Range("B2").Select
    P TypeName(Selection)
    ws.Shapes(1).Select
    P TypeName(Selection)
    P Selection.Name
    P Selection.ShapeRange.Count
    P Selection.ShapeRange.Name
    Selection.ShapeRange.Fill.ForeColor.RGB = RGB(1, 1, 1)
    P ws.Shapes(1).Fill.ForeColor.RGB
    Selection.Left = 55
    P ws.Shapes(1).Left
    ws.Shapes(2).Select False
    P TypeName(Selection)
    P Selection.Count
    P Selection.ShapeRange.Count
    ws.Shapes(3).Select
    P TypeName(Selection)
    P Selection.ShapeRange.Count
    ws.Shapes.SelectAll
    P TypeName(Selection)
    P Selection.Count
    ws.Range("A1").Select
    P TypeName(Selection)
    ws.Shapes.Range(Array("Oval 2", "Rectangle 1")).Select
    P TypeName(Selection)
    P Selection.ShapeRange.Count
    Selection.Delete
    P ws.Shapes.Count
    P TypeName(Selection)
    ws.Shapes.AddTextbox(1, 10, 10, 50, 20).Select
    P TypeName(Selection)
    Selection.Characters.Text = "Typed"
    P Selection.Text
    P Selection.Caption
    ws.Shapes.AddLine(10, 10, 50, 20).Select
    P TypeName(Selection)
    ws.Shapes.AddConnector(2, 10, 10, 50, 20).Select
    P TypeName(Selection)
    ws.Shapes.AddShape(9, 10, 10, 50, 20).Select
    P TypeName(Selection)
    ws.Shapes.AddShape(25, 10, 10, 50, 20).Select
    P TypeName(Selection)
    ws.Shapes.AddShape(33, 10, 10, 50, 20).Select
    P TypeName(Selection)
    ws.Shapes.Range(Array(1, 2)).Group.Select
    P TypeName(Selection)
    ws.Shapes.AddChart2(201, 51).Select
    P TypeName(Selection)
    P TypeName(ActiveChart)
    P ActiveChart.Name
    ws.Range("A1").Activate
    P TypeName(ActiveChart)
    Selected = Done()
End Function

Function Recorded() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = Fresh
    ActiveSheet.Shapes.AddShape(msoShapeRoundedRectangle, 72, 45, 144, 60).Select
    Selection.ShapeRange(1).TextFrame2.TextRange.Characters.Text = "Start"
    With Selection.ShapeRange(1).TextFrame2.TextRange.Characters(1, 5).ParagraphFormat
        .FirstLineIndent = 0
        .Alignment = msoAlignLeft
    End With
    With Selection.ShapeRange(1).TextFrame2.TextRange.Characters(1, 5).Font
        .NameComplexScript = "+mn-cs"
        .NameFarEast = "+mn-ea"
        .Fill.Visible = msoTrue
        .Fill.ForeColor.ObjectThemeColor = msoThemeColorLight1
        .Fill.ForeColor.TintAndShade = 0
        .Fill.ForeColor.Brightness = 0
        .Fill.Transparency = 0
        .Fill.Solid
        .Size = 11
        .Name = "+mn-lt"
    End With
    With Selection.ShapeRange.Fill
        .Visible = msoTrue
        .ForeColor.RGB = RGB(255, 192, 0)
        .Transparency = 0
        .Solid
    End With
    With Selection.ShapeRange.Line
        .Visible = msoTrue
        .ForeColor.ObjectThemeColor = msoThemeColorAccent1
        .ForeColor.TintAndShade = 0
        .ForeColor.Brightness = -0.25
        .Transparency = 0
        .Weight = 1.5
    End With
    Selection.ShapeRange.TextFrame2.VerticalAnchor = msoAnchorMiddle
    Selection.ShapeRange.TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
    Selection.ShapeRange.ScaleWidth 1.25, msoFalse, msoScaleFromTopLeft
    Selection.ShapeRange.ScaleHeight 0.75, msoFalse, msoScaleFromBottomRight
    Selection.ShapeRange.IncrementLeft 12.75
    Selection.ShapeRange.IncrementTop -6
    With ActiveSheet.Shapes(1)
        Ps .Name, .Left, .Top, .Width, .Height, .TextFrame2.TextRange.Text
        Ps .Fill.ForeColor.RGB, .Line.ForeColor.RGB, .Line.Weight
        Ps .TextFrame2.TextRange.Font.Name, .TextFrame2.TextRange.Font.Fill.ForeColor.RGB, .TextFrame2.TextRange.ParagraphFormat.Alignment
    End With
    ActiveSheet.Shapes.Range(Array("Rectangle: Rounded Corners 1")).Select: Er
    ActiveSheet.Shapes.Range(Array("Rounded Rectangle 1")).Select: Er
    P Selection.Name
    Selection.ShapeRange.Shadow.Type = msoShadow21
    Q Selection.ShapeRange.Shadow, "Visible", "Type", "Blur", "OffsetX", "OffsetY", "Transparency"
    Selection.Delete
    P ActiveSheet.Shapes.Count
    Recorded = Done()
End Function
