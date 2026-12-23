' The drawing objects of old: Rectangles, Buttons, DrawingObjects and so on, which macros still use and which Selection is.
Option Explicit

Function Made() As String
    Dim ws As Worksheet, o As Object, i As Long
    On Error Resume Next
    Set ws = Fresh
    Set o = ws.Rectangles.Add(10, 10, 50, 20): Er
    Q o, "Name", "Left", "Top", "Width", "Height", "Index", "Text", "Caption", "Placement", "Locked", "PrintObject", "Visible", "Enabled", "ZOrder", "OnAction", "Shadow", "RoundedCorners", "HorizontalAlignment", "VerticalAlignment", "Orientation", "AutoSize", "Formula", "LockedText"
    P TypeName(o)
    Set o = ws.Ovals.Add(70, 10, 50, 20): Er
    Ps TypeName(o), o.Name, o.Left, o.Width
    Set o = ws.Lines.Add(130, 10, 180, 30): Er
    Ps TypeName(o), o.Name, o.Left, o.Width, o.Height
    Q o, "ArrowHeadStyle", "ArrowHeadLength", "ArrowHeadWidth"
    Set o = ws.Arcs.Add(190, 10, 240, 30): Er
    Ps TypeName(o), o.Name, o.Left, o.Width
    Set o = ws.TextBoxes.Add(250, 10, 50, 20): Er
    Ps TypeName(o), o.Name, o.Left, o.Width
    o.Text = "Some words"
    Ps o.Text, o.Caption, o.Characters.Text, o.Characters.Count
    o.Characters(1, 4).Font.Bold = True
    o.Font.Size = 14
    Ps o.Characters(1, 1).Font.Size, o.Characters(1, 1).Font.Bold, o.Characters(6, 1).Font.Bold
    o.HorizontalAlignment = xlCenter: P o.HorizontalAlignment
    o.VerticalAlignment = xlBottom: P o.VerticalAlignment
    o.AutoSize = True: P o.AutoSize
    o.Interior.Color = RGB(200, 220, 240): P o.Interior.Color
    o.Interior.ColorIndex = 6: Ps o.Interior.Color, o.Interior.ColorIndex
    o.Border.Color = RGB(9, 8, 7): P o.Border.Color
    o.Border.Weight = xlMedium: P o.Border.Weight
    o.Border.LineStyle = xlDash: P o.Border.LineStyle
    P ws.Shapes(5).Line.Weight
    P ws.Shapes(5).Line.DashStyle
    o.Border.LineStyle = xlNone: Ps o.Border.LineStyle, ws.Shapes(5).Line.Visible
    o.Interior.ColorIndex = xlNone: Ps o.Interior.ColorIndex, ws.Shapes(5).Fill.Visible
    Made = Done()
End Function

Function Counted() As String
    Dim ws As Worksheet, i As Long, s As Shape, names As Variant, f As Object
    On Error Resume Next
    Set ws = Fresh
    For i = 1 To 12
        ws.Shapes.AddShape Choose(i, 1, 9, 5, 7, 25, 33, 61, 105, 109, 183, 92, 20), i * 10, i * 10, 40, 30
    Next
    ws.Shapes.AddTextbox 1, 1, 1, 40, 20
    ws.Shapes.AddLabel 1, 1, 1, 40, 20
    ws.Shapes.AddLine 1, 1, 40, 20
    For i = 1 To 3
        ws.Shapes.AddConnector i, 1, 1, 40, 20
    Next
    Set f = ws.Shapes.BuildFreeform(msoEditingAuto, 100, 100)
    f.AddNodes msoSegmentLine, msoEditingAuto, 150, 100
    f.AddNodes msoSegmentLine, msoEditingAuto, 150, 150
    f.ConvertToShape
    Set f = ws.Shapes.BuildFreeform(msoEditingAuto, 200, 100)
    f.AddNodes msoSegmentLine, msoEditingAuto, 250, 100
    f.AddNodes msoSegmentLine, msoEditingAuto, 250, 150
    f.AddNodes msoSegmentLine, msoEditingAuto, 200, 100
    f.ConvertToShape
    ws.Shapes.AddTextEffect 0, "Word", "Arial", 20, 0, 0, 10, 10
    ws.Shapes.AddChart2 201, 51, 100, 10, 100, 60
    ws.Shapes.Range(Array(1, 2)).Group
    For Each s In ws.Shapes
        Ps s.Name, s.Type, s.AutoShapeType, TypeName(s.DrawingObject)
    Next
    names = Array("Rectangles", "Ovals", "Arcs", "Lines", "TextBoxes", "Pictures", "GroupObjects", "Drawings", "Buttons", "CheckBoxes", "DrawingObjects", "ChartObjects", "OLEObjects", "Labels")
    For i = 0 To UBound(names)
        T names(i) & " " & CallByName(ws, names(i), VbMethod).Count
    Next
    P TypeName(ws.Rectangles)
    P TypeName(ws.Rectangles(1))
    P ws.Rectangles(1).Name
    P ws.Rectangles("Heart 8").Name: Er
    P ws.DrawingObjects(3).Name
    P TypeName(ws.DrawingObjects(3))
    P TypeName(ws.DrawingObjects("TextBox 13"))
    P ws.DrawingObjects(Array(1, 2)).Count: Er
    ws.Rectangles.Visible = False
    P ws.Rectangles(2).Visible
    P ws.Ovals(1).Visible: Er
    ws.TextBoxes.Delete
    P ws.TextBoxes.Count
    ws.DrawingObjects.Delete
    P ws.Shapes.Count
    Counted = Done()
End Function

Function Buttons1() As String
    Dim ws As Worksheet, b As Object, c As Object
    On Error Resume Next
    Set ws = Fresh
    Set b = ws.Buttons.Add(10, 10, 80, 25): Er
    Ps TypeName(b), b.Name, b.Left, b.Top, b.Width, b.Height, b.Caption, b.OnAction
    b.Caption = "Press": P b.Caption
    b.Text = "Press it": P b.Caption
    b.Characters.Text = "Now": P b.Text
    b.OnAction = "Act": P b.OnAction
    b.Name = "btn": P ws.Shapes(1).Name
    b.Font.Bold = True: P b.Font.Bold
    b.Font.Size = 12: P b.Font.Size
    P ws.Shapes("btn").Type
    P ws.Shapes("btn").FormControlType
    P ws.Shapes("btn").AutoShapeType
    P ws.Buttons.Count
    P ws.Buttons("btn").Caption
    P TypeName(ws.Shapes("btn").OLEFormat.Object)
    P ws.Shapes("btn").OLEFormat.Object.Caption
    P ws.Shapes("btn").TextFrame.Characters.Text
    Set c = ws.CheckBoxes.Add(10, 50, 80, 15): Er
    Ps TypeName(c), c.Name, c.Caption, c.Value
    c.Value = xlOn: P c.Value
    c.LinkedCell = "C3": P c.LinkedCell
    P ws.Range("C3").Value
    c.Value = xlOff: P ws.Range("C3").Value
    P ws.Shapes(2).ControlFormat.Value
    ws.Shapes(2).ControlFormat.Value = 1
    P ws.Range("C3").Value
    ws.Buttons.Delete
    P ws.Shapes.Count
    Buttons1 = Done()
End Function

Function Controls1() As String
    Dim ws As Worksheet, s As Shape, d As Object, i As Long
    On Error Resume Next
    Set ws = Fresh
    For i = 0 To 9
        Set s = Nothing
        Set s = ws.Shapes.AddFormControl(i, 10 + i * 50, 10, 45, 30): Er
        If Not s Is Nothing Then
            Ps i, s.Name, s.Type, s.FormControlType, TypeName(s.OLEFormat.Object), s.Left, s.Width, s.Height
            Q s.ControlFormat, "Value", "Max", "Min", "SmallChange", "LargeChange", "LinkedCell", "ListFillRange", "ListCount", "ListIndex", "DropDownLines", "MultiSelect", "PrintObject", "Enabled", "LockedText"
        End If
    Next
    ws.Range("A1:A4").Value = Application.Transpose(Array("one", "two", "three", "four"))
    Set s = ws.Shapes.AddFormControl(xlDropDown, 10, 100, 80, 20)
    With s.ControlFormat
        .ListFillRange = "A1:A4"
        .LinkedCell = "B1"
        .DropDownLines = 5
        P .ListCount
        P .List(2)
        .Value = 3
        P .ListIndex
        P ws.Range("B1").Value
    End With
    Set d = ws.DropDowns.Add(10, 130, 80, 20)
    d.AddItem "red": d.AddItem "green": d.AddItem "blue", 1
    Ps d.ListCount, d.List(1), d.List(2), d.List(3), d.ListIndex, d.Value
    d.ListIndex = 2: Ps d.Value, d.List(d.ListIndex)
    d.RemoveItem 1: Ps d.ListCount, d.List(1)
    d.List = Array("x", "y"): Ps d.ListCount, d.List(2)
    d.RemoveAllItems: P d.ListCount
    Set d = ws.ListBoxes.Add(100, 130, 80, 60)
    d.List = Array("x", "y", "z")
    d.MultiSelect = xlExtended: P d.MultiSelect
    d.Selected(2) = True: Ps d.Selected(1), d.Selected(2)
    Set d = ws.ScrollBars.Add(200, 130, 20, 60)
    d.Min = 5: d.Max = 50: d.SmallChange = 2: d.LargeChange = 7: d.Value = 20: d.LinkedCell = "B2"
    Ps d.Min, d.Max, d.SmallChange, d.LargeChange, d.Value, ws.Range("B2").Value
    d.Value = 99: Er: P d.Value
    Controls1 = Done()
End Function

Function Framed() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set ws = Fresh
    Set s = ws.Shapes.AddShape(1, 10, 10, 100, 50)
    P s.TextFrame.AutoSize: Er
    s.TextFrame.Characters.Text = "Text in it"
    P s.TextFrame.AutoSize: Er
    P s.TextFrame.AutoMargins: Er
    s.TextFrame.AutoMargins = False: Er
    s.TextFrame.AutoSize = True: Er
    P s.TextFrame.AutoSize: Er
    Ps s.Width, s.Height
    With s.TextFrame.Characters(1, 4).Font
        .Name = "Arial": .Size = 16: .Bold = True: .Italic = True: .Underline = xlUnderlineStyleSingle: .Color = RGB(255, 0, 0): .Strikethrough = True: .Superscript = True
    End With
    Q s.TextFrame.Characters(1, 4).Font, "Name", "Size", "Bold", "Italic", "Underline", "Color", "ColorIndex", "Strikethrough", "Superscript", "Subscript", "FontStyle", "ThemeColor", "TintAndShade", "ThemeFont"
    Q s.TextFrame.Characters.Font, "Name", "Size", "Bold", "Italic", "Underline", "Color", "ColorIndex", "Strikethrough", "Superscript", "Subscript", "FontStyle"
    Q s.TextFrame.Characters(6, 2).Font, "Name", "Size", "Bold", "Italic", "Underline", "Color", "ColorIndex"
    s.TextFrame.Characters(6, 2).Font.ColorIndex = 5
    P s.TextFrame2.TextRange.Characters(6, 2).Font.Fill.ForeColor.RGB
    s.TextFrame.Characters(6, 2).Font.FontStyle = "Bold Italic"
    Ps s.TextFrame2.TextRange.Characters(6, 2).Font.Bold, s.TextFrame2.TextRange.Characters(6, 2).Font.Italic
    s.TextFrame.Characters(1, 5).Delete
    P s.TextFrame.Characters.Text
    s.TextFrame.Characters(4).Insert "!!"
    P s.TextFrame.Characters.Text
    P s.TextFrame.Characters.Caption
    P s.TextFrame.Characters(2, 2).Text
    P s.TextFrame.Characters.Count
    Framed = Done()
End Function

Function Themes() As String
    Dim i As Long
    On Error Resume Next
    P TypeName(ActiveWorkbook.Theme)
    With ActiveWorkbook.Theme.ThemeColorScheme
        P .Count
        For i = 1 To 12
            Ps i, Hex$(.Colors(i).RGB), .Colors(i).ThemeColorSchemeIndex
        Next
        P .Colors(13).RGB: Er
        .Colors(5).RGB = RGB(10, 20, 30)
        P .Colors(5).RGB
        P TypeName(.Colors(5))
    End With
    With ActiveWorkbook.Theme.ThemeFontScheme
        Ps .MajorFont(1).Name, .MinorFont(1).Name, .MajorFont.Count, TypeName(.MajorFont), TypeName(.MajorFont(1))
        .MinorFont(1).Name = "Verdana"
        P .MinorFont(1).Name
    End With
    P TypeName(ActiveWorkbook.Theme.ThemeEffectScheme)
    P ActiveSheet.Range("A1").Font.Name
    Themes = Done()
End Function
