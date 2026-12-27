' The boxes of notes: their outlines and proportions, what fills them, their letters, margins and fitted sizes, their order, their shadows, and a box that is selected.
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

Private Sub G(o As Object, n As String)
    Dim v, x As Object
    On Error Resume Next
    Err.Clear
    Set x = CallByName(o, n, VbGet)
    If Err.Number = 0 Then
        W n, x
        If Not x Is Nothing Then W x.Count
        Err.Clear
    Else
        Err.Clear
        v = CallByName(o, n, VbGet)
        If Err.Number <> 0 Then E n Else W n, v
    End If
End Sub

Private Sub L(o As Object, n As String, v)
    On Error Resume Next
    Err.Clear
    CallByName o, n, VbLet, v
    E "set " & n
    G o, n
End Sub

Private Sub M(o As Object, n As String)
    Dim v
    On Error Resume Next
    Err.Clear
    v = CallByName(o, n, VbMethod)
    If Err.Number <> 0 Then E n Else W n, v
End Sub

Private Function Note(ws As Object, i, words) As Object
    Set Note = Light(ws.Cells(1 + 6 * i, 2).AddComment(CStr(words)))
    Note.Visible = True
End Function

Private Function Own(name) As String
    Own = Environ$("TEMP") & "\freeslate-" & name
End Function

Private Sub Size(s As Object, what)
    said = said & what & ": " & s.Width & " x " & s.Height & vbLf
End Sub

Private Sub Filled(f As Object, what)
    Dim n
    On Error Resume Next
    said = said & what & ": " & f.Visible & " " & f.Type & " " & Hex(f.ForeColor.RGB) & " " & Hex(f.BackColor.RGB) & " " & Round(f.Transparency, 2)
    For Each n In Array("GradientColorType", "GradientStyle", "GradientVariant", "GradientDegree", "PresetGradientType", "Pattern", "TextureType")
        Err.Clear
        said = said & " " & Round(CallByName(f, n, VbGet), 3)
        If Err.Number <> 0 Then said = said & " E" & Err.Number
    Next
    said = said & vbLf
    Err.Clear
End Sub

Public Function Outlines() As String
    Dim wb As Workbook, ws As Object, c As Object, k, i, s
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set c = Note(ws, 0, "one"): W c.Shape.AutoShapeType, c.Shape.Type, c.Shape.Adjustments.Count
    For k = 1 To 137
        c.Shape.AutoShapeType = k
        s = k & ":" & c.Shape.AutoShapeType
        If k < 109 Or k > 124 Then
            For i = 1 To 8
                Err.Clear
                s = s & " " & Round(c.Shape.Adjustments(i), 4)
                If Err.Number <> 0 Then Exit For
            Next
        End If
        said = said & s & IIf(k Mod 4 = 0, vbLf, "; ")
    Next
    Err.Clear
    For Each k In Array(0, 138, 160, 183, -2)
        c.Shape.AutoShapeType = k: E "kind " & k
        W c.Shape.AutoShapeType
    Next
    c.Shape.AutoShapeType = 5: c.Shape.Adjustments(0) = 0.1: E "place 0"
    c.Shape.Adjustments(2) = 0.1: E "place 2"
    c.Shape.Adjustments(9) = 0.1: E "place 9"
    wb.Close False
    Outlines = Told()
End Function

Public Function Limits() As String
    Dim wb As Workbook, ws As Object, c As Object, k, v, s
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1): Set c = Note(ws, 0, "one")
    For Each k In Array(2, 3, 4, 5, 6, 7, 11, 13, 14, 15, 16, 17, 18, 21, 23, 26, 31, 33, 36, 41, 45, 57, 60, 91, 93, 97, 99, 105)
        c.Shape.AutoShapeType = k: s = k & ":"
        For Each v In Array(0.1, 0.4, 0.7, 3, -3)
            c.Shape.Adjustments(1) = v
            s = s & " " & Round(c.Shape.Adjustments(1), 4)
            If Err.Number <> 0 Then s = s & " E" & Err.Number: Err.Clear
        Next
        said = said & s & vbLf
    Next
    wb.Close False
    Limits = Told()
End Function

Public Function Gradients() As String
    Dim wb As Workbook, ws As Object, f As Object, s, v
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1): Set f = Note(ws, 0, "one").Shape.Fill
    Filled f, "new"
    f.ForeColor.RGB = 255: f.BackColor.RGB = 65535
    Filled f, "colors"
    For Each s In Array(1, 2, 3, 4, 5, 6, 7, 0)
        For v = 1 To 5
            f.Solid: Err.Clear
            f.TwoColorGradient s, v: E "two " & s & " " & v
            Filled f, s & " " & v
        Next
    Next
    For Each v In Array(0, 0.2, 0.5, 0.75, 1, 1.5)
        f.Solid: f.ForeColor.RGB = 16711680: Err.Clear
        f.OneColorGradient 1, 1, CSng(v): E "one " & v
        Filled f, "one " & v
    Next
    For v = 1 To 25
        f.Solid: Err.Clear
        f.PresetGradient 1 + v Mod 5, 1 + v Mod 4, v: E "preset " & v
        said = said & v & ": " & f.Type & " " & Hex(f.ForeColor.RGB) & " " & Hex(f.BackColor.RGB) & " " & f.GradientStyle & " " & f.GradientVariant & vbLf
    Next
    wb.Close False
    Gradients = Told()
End Function

Public Function Patterns() As String
    Dim wb As Workbook, ws As Object, f As Object, n
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1): Set f = Note(ws, 0, "one").Shape.Fill
    For Each n In Array(1, 2, 17, 33, 48, 49, 54, 0)
        f.Solid: Err.Clear
        f.Patterned n: E "pattern " & n
        Filled f, "pattern " & n
    Next
    f.Patterned 5: f.ForeColor.RGB = 255: f.BackColor.RGB = 13434879: Filled f, "colored"
    f.Transparency = 0.25: E "clear": Filled f, "clear"
    f.Visible = False: Filled f, "hidden"
    f.Visible = True: Filled f, "seen"
    f.Background: E "Background"
    For Each n In Array("GradientAngle", "RotateWithObject", "TextureTile", "TextureOffsetX", "TextureHorizontalScale", "TextureAlignment")
        L f, CStr(n), 1
    Next
    G f, "GradientStops": G f, "PictureEffects"
    f.UserPicture Own("no-such-picture.png"): E "missing picture"
    wb.Close False
    Patterns = Told()
End Function

Public Function Margins() As String
    Dim wb As Workbook, ws As Object, f As Object, n
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1): Set f = Note(ws, 0, "one").Shape.TextFrame
    W f.AutoMargins, f.MarginLeft, f.MarginTop, f.MarginRight, f.MarginBottom, f.AutoSize, f.Orientation, f.ReadingOrder, f.HorizontalAlignment, f.VerticalAlignment
    f.MarginLeft = 20: E "left": W f.AutoMargins, f.MarginLeft, f.MarginTop
    f.AutoMargins = False: W f.AutoMargins, f.MarginLeft, f.MarginTop
    f.MarginTop = 0: f.MarginBottom = 2000: E "bottom": W f.MarginTop, f.MarginBottom
    f.MarginRight = -1: E "right": W f.MarginRight
    f.AutoMargins = True: W f.AutoMargins, f.MarginLeft, f.MarginTop, f.MarginRight, f.MarginBottom
    For Each n In Array(1, 2, 3, 4, 5, 6, 0, 7)
        f.Orientation = n: E "orientation " & n: W f.Orientation
    Next
    For Each n In Array(-4108, -4152, -4130, -4117, -4131, 5): f.HorizontalAlignment = n: E "across " & n: W f.HorizontalAlignment: Next
    For Each n In Array(-4108, -4107, -4130, -4117, -4160, 5): f.VerticalAlignment = n: E "down " & n: W f.VerticalAlignment: Next
    For Each n In Array(-5003, -5004, -5002): f.ReadingOrder = n: E "reading " & n: W f.ReadingOrder: Next
    wb.Close False
    Margins = Told()
End Function

Public Function Fitted() As String
    Dim wb As Workbook, ws As Object, s As Object, c As Object, i, k, f
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1): i = 0
    For Each f In Array("Tahoma", "Arial", "Segoe UI")
        For Each k In Array("Note 11", "a", "The quick brown fox jumps over the lazy dog and runs away from it", "One" & vbLf & "Two lines here", "x" & vbLf & vbLf & "y")
            Set s = Note(ws, i, k).Shape: i = i + 1
            s.TextFrame.Characters.Font.Name = f: s.TextFrame.AutoSize = True: Size s, f & " " & Len(k)
        Next
    Next
    For Each k In Array(8, 10, 11, 12, 14, 18, 24)
        Set s = Note(ws, i, "Size " & k).Shape: i = i + 1
        s.TextFrame.Characters.Font.Name = "Tahoma": s.TextFrame.Characters.Font.Size = k: s.TextFrame.AutoSize = True: Size s, "size " & k
    Next
    Set c = Note(ws, i, "The quick brown fox jumps over the lazy dog and runs away from it"): Set s = c.Shape
    Size s, "new": W s.TextFrame.AutoSize
    s.TextFrame.AutoSize = True: Size s, "fitted"
    s.Width = 200: Size s, "width": W s.TextFrame.AutoSize
    s.TextFrame.AutoSize = True: c.Text "Short": Size s, "text": W s.TextFrame.AutoSize
    c.Text " and more", 6: Size s, "more text"
    s.TextFrame.Characters.Font.Size = 20: Size s, "font"
    s.TextFrame.Characters.Text = "Other": Size s, "characters"
    s.TextFrame.MarginLeft = 20: Size s, "margin"
    s.TextFrame.MarginTop = 20: Size s, "margin above"
    s.TextFrame.Orientation = 2: Size s, "turned"
    s.TextFrame.Orientation = 5: Size s, "stacked"
    s.TextFrame.Orientation = 1: Size s, "back"
    s.AutoShapeType = 9: Size s, "oval"
    s.AutoShapeType = 5: Size s, "round"
    s.AutoShapeType = 1: Size s, "plain"
    s.Line.Weight = 6: Size s, "thick line"
    s.Left = 100: W s.TextFrame.AutoSize
    s.ScaleWidth 2, 0: Size s, "scaled": W s.TextFrame.AutoSize
    wb.Close False
    Fitted = Told()
End Function

' New notes have bold letters on a desktop with Windows' own fonts and light ones on another.
Private Function Light(c As Object) As Object
    c.Shape.TextFrame.Characters.Font.Bold = False
    Set Light = c
End Function

Private Sub Letters(c As Object, what)
    Dim i, s
    For i = 1 To Len(c.Text)
        s = s & IIf(c.Shape.TextFrame.Characters(i, 1).Font.Bold, "B", "-")
    Next
    said = said & what & ": " & Replace(c.Text, vbLf, "|") & " " & s & " " & c.Shape.TextFrame.Characters.Font.Name & " " & c.Shape.TextFrame.Characters.Font.Size & vbLf
End Sub

Public Function Words() As String
    Dim wb As Workbook, ws As Object, c As Object
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set c = Light(ws.Range("A1").AddComment("one")): Letters c, "added"
    Set c = ws.Range("A2").AddComment: c.Text "two": Light c: Letters c, "Text"
    c.Text "four", 3, False: Letters c, "inserted"
    Set c = ws.Range("A3").AddComment: c.Shape.TextFrame.Characters.Text = "other": Light c: Letters c, "Characters"
    ws.Range("A5").NoteText "by note": Light ws.Range("A5").Comment: Letters ws.Range("A5").Comment, "NoteText"
    Set c = Light(ws.Range("A6").AddComment("abc")): c.Shape.TextFrame.Characters(2, 1).Font.Bold = True: Letters c, "one bold"
    c.Text "xyz": Letters c, "text after"
    Set c = ws.Range("A7").AddComment("abc"): c.Shape.TextFrame.Characters.Font.Bold = True: c.Text "x": Letters c, "text after all bold"
    c.Text "abc", 2: Letters c, "further"
    c.Shape.TextFrame.Characters(2, 1).Delete: Letters c, "deleted"
    c.Shape.TextFrame.Characters(2, 0).Insert "zz": Letters c, "none of them"
    Set c = Light(ws.Range("A8").AddComment("abcdef"))
    c.Text "X", 1, True: E "over 1": Letters c, "over 1"
    c.Text "XYZ", 0: E "from 0": Letters c, "from 0"
    c.Text "XYZ", 3: E "from 3": Letters c, "from 3"
    c.Text "XYZ", 9, False: E "at 9": Letters c, "at 9"
    c.Text "": E "nothing": Letters c, "nothing"
    c.Shape.TextFrame.Characters(3).Insert "Q": Letters c, "from the third"
    c.Shape.TextFrame.Characters(2, 9).Text = "R": Letters c, "beyond the end"
    c.Shape.TextFrame.Characters(7, 1).Text = "S": Letters c, "behind the end"
    c.Shape.TextFrame.Characters(0, 1).Text = "T": Letters c, "before the first"
    wb.Close False
    Words = Told()
End Function

Private Sub Places(ws As Object, what)
    Dim i
    said = said & what & ":"
    For i = 1 To ws.Shapes.Count
        said = said & " " & ws.Shapes(i).TextFrame.Characters.Text & "=" & ws.Shapes(i).ZOrderPosition
    Next
    said = said & " /"
    For i = 1 To ws.Comments.Count
        said = said & " " & ws.Comments(i).Text
    Next
    said = said & vbLf
End Sub

Public Function Order() As String
    Dim wb As Workbook, ws As Object, a, b, c, n
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set c = Note(ws, 2, "C"): Set a = Note(ws, 0, "A"): Set b = Note(ws, 1, "B")
    ws.Shapes.AddShape(1, 300, 10, 40, 40).TextFrame.Characters.Text = "S"
    Places ws, "new"
    For Each n In Array(0, 1, 2, 3, 4, 5)
        c.Shape.ZOrder n: E "C " & n: Places ws, "C " & n
    Next
    a.Shape.ZOrder 0: Places ws, "A front"
    ws.Shapes(1).ZOrder 0: Places ws, "S front"
    b.Delete: Places ws, "without B"
    Set b = Note(ws, 1, "B"): Places ws, "with B"
    ws.Range("A1").EntireRow.Insert: Places ws, "row above"
    W ws.TextBoxes.Count, ws.DrawingObjects.Count, ws.TextBoxes(1).Text, ws.TextBoxes(3).Name
    For n = 1 To ws.Shapes.Count: said = said & ws.Shapes(n).Name & "; ": Next
    said = said & vbLf
    wb.Close False
    Order = Told()
End Function

Public Function Shadows() As String
    Dim wb As Workbook, ws As Object, x As Object, n
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1): Set x = Note(ws, 0, "one").Shape.Shadow
    W x.Visible, x.Type, x.ForeColor.RGB, x.OffsetX, x.OffsetY, x.Transparency, x.Obscured
    x.Visible = True: W x.Visible, x.Type, x.ForeColor.RGB, x.OffsetX, x.OffsetY, x.Transparency, x.Obscured
    x.ForeColor.RGB = 255: x.OffsetX = 5: x.OffsetY = 3: x.Transparency = 0.5: E "looks"
    W x.Visible, x.Type, x.ForeColor.RGB, x.OffsetX, x.OffsetY, Round(x.Transparency, 2), x.Obscured
    x.Obscured = False: W x.Obscured, x.Visible
    G x, "Size": G x, "Blur": G x, "Style"
    x.Visible = False: W x.Visible, x.Type, x.ForeColor.RGB, x.OffsetX
    wb.Close False
    Shadows = Told()
End Function

Public Function Chosen() As String
    Dim wb As Workbook, ws As Object, c As Object, x As Object, n
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1): Set c = Light(ws.Range("B3").AddComment("First note"))
    ws.Shapes.AddShape 1, 300, 10, 40, 40
    c.Shape.Select: E "hidden": W Selection
    c.Visible = True: c.Shape.Select: E "shown": Set x = Selection: W x
    For Each n In Array("Name", "Index", "Placement", "PrintObject", "Locked", "LockedText", "AddIndent", "AutoSize", "Caption", "Text", "Formula", "HorizontalAlignment", "VerticalAlignment", "Orientation", "ReadingOrder", "RoundedCorners", "Shadow", "Visible", "Enabled", "OnAction")
        G x, CStr(n)
    Next
    W x.Font.Name, x.Font.Size, x.Font.Bold, x.Interior.Color, x.Border.Color, x.Border.LineStyle, x.Border.Weight, x.Characters.Text
    W x.Interior.ColorIndex, x.Border.ColorIndex, x.Font.ColorIndex, x.Interior.Pattern, x.Interior.TintAndShade
    x.Font.Size = 14: x.Font.Bold = True: x.Font.Color = 255: W c.Shape.TextFrame.Characters.Font.Size, c.Shape.TextFrame.Characters.Font.Bold, c.Shape.TextFrame.Characters.Font.Color
    x.Interior.Color = 65535: W c.Shape.Fill.ForeColor.RGB
    For Each n In Array(1, 2, -4138, 4)
        x.Border.Weight = n: E "weight " & n: W c.Shape.Line.Weight, x.Border.Weight
    Next
    x.Border.LineStyle = -4115: E "dash": x.Border.ThemeColor = 5: E "border's theme": x.Border.ColorIndex = 5: W x.Border.Color, x.Border.ColorIndex, x.Border.LineStyle
    x.Border.Color = 255: W c.Shape.Line.ForeColor.RGB
    x.Interior.ColorIndex = 5: W x.Interior.Color, x.Interior.ColorIndex: x.Interior.ColorIndex = -4142: W x.Interior.ColorIndex, c.Shape.Fill.Visible
    x.Interior.ColorIndex = -4105: W x.Interior.ColorIndex, x.Interior.Color, c.Shape.Fill.Visible: x.Interior.ThemeColor = 5: E "theme": x.Interior.TintAndShade = 0.5: E "tint": W x.Interior.Color
    x.HorizontalAlignment = -4108: x.VerticalAlignment = -4107: W c.Shape.TextFrame.HorizontalAlignment, c.Shape.TextFrame.VerticalAlignment
    For Each n In Array(-4171, -4170, -4166, -4128)
        x.Orientation = n: E "orientation " & n: W c.Shape.TextFrame.Orientation, x.Orientation
    Next
    x.RoundedCorners = True: W c.Shape.AutoShapeType: x.RoundedCorners = False: W c.Shape.AutoShapeType
    x.Text = "New": W c.Text: x.Caption = "Other": W c.Text
    x.Name = "Mine": W c.Shape.Name
    x.Left = 200: x.Top = 100: x.Width = 90: x.Height = 50: W c.Shape.Left, c.Shape.Top, c.Shape.Width, c.Shape.Height
    x.Placement = 1: x.Locked = False: x.PrintObject = False: W c.Shape.Placement, c.Shape.Locked, x.PrintObject
    x.Visible = False: W c.Visible, x.Visible: x.Visible = True: W c.Visible, x.Visible
    x.Formula = "=A1": E "formula": x.OnAction = "abc": E "macro": W x.OnAction
    W ws.Shapes.Range(Array("Mine")).Count, ws.Shapes.Range(2).Name
    ws.Shapes(1).Select: W TypeName(Selection): ws.Range("A1").Select: W TypeName(Selection)
    ws.Shapes.SelectAll: W TypeName(Selection), Selection.ShapeRange.Count
    W c.Shape.DrawingObject, c.Shape.DrawingObject.Name
    c.Shape.Select: x.Delete: W TypeName(Selection), ws.Comments.Count, ws.Shapes.Count
    wb.Close False
    Chosen = Told()
End Function

Public Function Members() As String
    Dim wb As Workbook, ws As Object, s As Object, n
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1): Set s = Note(ws, 0, "one").Shape
    For Each n In Array("HasDiagram", "HasDiagramNode", "ConnectionSiteCount", "Connector", "HasChart", "HasTable", "HasSmartArt", "Child", "VerticalFlip", "HorizontalFlip", "Rotation", "LockAspectRatio", "BlackWhiteMode", "AlternativeText", "Type", "OnAction", "Title", "Decorative", "GraphicStyle", "ShapeStyle", "BackgroundStyle")
        G s, CStr(n)
    Next
    For Each n In Array("Callout", "Nodes", "PictureFormat", "TextEffect", "ConnectorFormat", "GroupItems", "ParentGroup", "TextFrame2", "Glow", "SoftEdge", "Reflection", "Chart", "SmartArt")
        G s, CStr(n)
    Next
    For n = 0 To 11: s.BlackWhiteMode = n: E "bw " & n: W s.BlackWhiteMode: Next
    s.Rotation = 20: E "Rotation": W s.Rotation
    M s, "Duplicate": M s, "Ungroup"
    s.Duplicate: E "Duplicate": s.Ungroup: E "Ungroup"
    W s.PictureFormat.Brightness: E "PictureFormat": W s.Callout.Type: E "Callout": W s.Nodes.Count: E "Nodes": W s.Vertices: E "Vertices": W s.TextEffect.Text: E "TextEffect"
    s.IncrementRotation 10: E "IncrementRotation": s.Flip 0: E "Flip": W s.Rotation, s.HorizontalFlip
    s.LockAspectRatio = True: s.Width = s.Width * 2: W s.Width, s.Height
    s.AlternativeText = "words": W s.AlternativeText
    wb.Close False
    Members = Told()
End Function

Public Function Saved() As String
    Dim wb As Workbook, ws As Object, c As Object, k, i, name
    On Error Resume Next
    Application.DisplayAlerts = False
    For Each k In Array(51, 56, 50)
        Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
        Set c = Note(ws, 0, "arrow"): c.Shape.AutoShapeType = 33: c.Shape.Adjustments(1) = 0.6
        Set c = Note(ws, 1, "gradient"): c.Shape.Fill.ForeColor.RGB = 255: c.Shape.Fill.BackColor.RGB = 65535: c.Shape.Fill.TwoColorGradient 3, 2
        Set c = Note(ws, 2, "one color"): c.Shape.Fill.ForeColor.RGB = 16711680: c.Shape.Fill.OneColorGradient 1, 1, 0.2
        Set c = Note(ws, 3, "middle"): c.Shape.Fill.ForeColor.RGB = 255: c.Shape.Fill.BackColor.RGB = 65535: c.Shape.Fill.TwoColorGradient 7, 2
        Set c = Note(ws, 4, "turned"): c.Shape.TextFrame.Orientation = 2: c.Shape.TextFrame.MarginLeft = 20
        Set c = Note(ws, 5, "shadow"): c.Shape.Shadow.Visible = True: c.Shape.Shadow.ForeColor.RGB = 255: c.Shape.Shadow.OffsetX = 5
        Set c = Note(ws, 6, "line"): c.Shape.Line.Weight = 3: c.Shape.Line.DashStyle = 4: c.Shape.Line.ForeColor.RGB = 255: c.Shape.Fill.Transparency = 0.5
        ws.Comments(2).Shape.ZOrder 0
        Err.Clear
        name = Own("boxes" & Choose(IIf(k = 51, 1, IIf(k = 56, 2, 3)), ".xlsx", ".xls", ".xlsb"))
        wb.SaveAs name, k: E "save " & k
        wb.Close False
        Set wb = Workbooks.Open(name): E "open " & k
        Set ws = wb.Worksheets(1)
        For i = 1 To ws.Shapes.Count: said = said & " " & ws.Shapes(i).TextFrame.Characters.Text: Next
        said = said & vbLf
        W ws.Comments(1).Shape.AutoShapeType, Round(ws.Comments(1).Shape.Adjustments(1), 3)
        For i = 2 To 4: Filled ws.Comments(i).Shape.Fill, ws.Comments(i).Text: Next
        With ws.Comments(5).Shape.TextFrame: W .Orientation, .MarginLeft, .MarginTop, .AutoMargins: End With
        With ws.Comments(6).Shape.Shadow: W .Visible, .ForeColor.RGB, .OffsetX, .OffsetY: End With
        With ws.Comments(7).Shape: W .Line.Weight, .Line.DashStyle, .Line.ForeColor.RGB, Round(.Fill.Transparency, 2): End With
        wb.Close False
        Kill name
    Next
    Saved = Told()
End Function
