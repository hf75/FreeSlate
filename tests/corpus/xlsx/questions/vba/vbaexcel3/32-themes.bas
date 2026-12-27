' The colors, fonts and effects of a theme in files of their own, and the look a macro gives all new shapes.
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

Private Function Own(name) As String
    Own = Environ$("TEMP") & "\freeslate-" & name
End Function

Private Sub Colors(wb As Workbook, what)
    Dim i, s
    For i = 1 To 12
        s = s & " " & Hex(wb.Theme.ThemeColorScheme.Colors(i).RGB)
    Next
    said = said & what & ":" & s & vbLf
End Sub

Private Sub Look(s As Object, what)
    On Error Resume Next
    said = said & what & ": " & s.Fill.Visible & " " & IIf(s.Fill.Visible, Hex(s.Fill.ForeColor.RGB), "") & ", line " & s.Line.Visible & " " & IIf(s.Line.Weight >= 1 And s.Line.Weight < 2, "thin", Round(s.Line.Weight, 2)) & " " & Hex(s.Line.ForeColor.RGB) & " " & s.Line.DashStyle & ", shadow " & s.Shadow.Visible
    Err.Clear
    said = said & ", letters " & s.TextFrame2.TextRange.Font.Size & " " & s.TextFrame2.TextRange.Font.Bold & " " & Hex(s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB) & " " & s.TextFrame2.TextRange.ParagraphFormat.Alignment
    said = said & ", frame " & Round(s.TextFrame2.MarginLeft, 1) & " " & s.TextFrame2.VerticalAnchor & " " & s.TextFrame2.WordWrap
    said = said & " " & s.TextFrame2.HasText & " E" & Err.Number & vbLf
    Err.Clear
End Sub

Public Function Schemes() As String
    Dim wb As Workbook, a As Workbook, i
    On Error Resume Next
    Set wb = Workbooks.Add
    For i = 1 To 12
        wb.Theme.ThemeColorScheme.Colors(i).RGB = RGB(10 * i, 255 - 10 * i, 5 * i)
    Next
    wb.Theme.ThemeFontScheme.MajorFont(1).Name = "Georgia": wb.Theme.ThemeFontScheme.MinorFont(1).Name = "Verdana"
    Kill Own("colors.xml"): Kill Own("fonts.xml"): Err.Clear
    wb.Theme.ThemeColorScheme.Save Own("colors.xml"): E "save colors"
    wb.Theme.ThemeFontScheme.Save Own("fonts.xml"): E "save fonts"
    W Dir(Own("colors.xml")), Dir(Own("fonts.xml"))
    Set a = Workbooks.Add
    a.Theme.ThemeColorScheme.Load Own("colors.xml"): E "load colors"
    Colors a, "loaded": W a.Theme.ThemeFontScheme.MajorFont(1).Name = "Georgia"
    a.Theme.ThemeFontScheme.Load Own("fonts.xml"): E "load fonts"
    W a.Theme.ThemeFontScheme.MajorFont(1).Name, a.Theme.ThemeFontScheme.MinorFont(1).Name
    W a.Styles("Normal").Font.Name
    a.Theme.ThemeColorScheme.Load Own("fonts.xml"): E "colors from fonts"
    a.Theme.ThemeFontScheme.Load Own("colors.xml"): E "fonts from colors"
    a.Theme.ThemeEffectScheme.Load Own("colors.xml"): E "effects from colors"
    a.Theme.ThemeColorScheme.Load Own("none.xml"): E "colors from nothing"
    a.Theme.ThemeFontScheme.Load Own("none.xml"): E "fonts from nothing"
    a.Theme.ThemeEffectScheme.Load Own("none.xml"): E "effects from nothing"
    a.Theme.ThemeColorScheme.Save Own("no folder\colors.xml"): E "into no folder"
    a.Theme.ThemeColorScheme.Save Own("colors.xml"): E "once more"
    Kill Own("colors.xml"): Kill Own("fonts.xml")
    a.Close False: wb.Close False
    Schemes = Told()
End Function

Public Function Defaults() As String
    Dim wb As Workbook, ws As Object, s As Object, k
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    For k = 1 To 12
        wb.Theme.ThemeColorScheme.Colors(k).RGB = RGB(10 * k, 255 - 10 * k, 5 * k)
    Next
    Set s = ws.Shapes.AddShape(1, 10, 10, 60, 40)
    s.Fill.ForeColor.RGB = 65280: s.Line.Weight = 4: s.Line.DashStyle = 4: s.Shadow.Visible = True
    s.TextFrame2.TextRange.Text = "abc": s.TextFrame2.TextRange.Font.Size = 20: s.TextFrame2.TextRange.Font.Bold = True: s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = 255
    s.TextFrame2.TextRange.ParagraphFormat.Alignment = 2: s.TextFrame2.MarginLeft = 20: s.TextFrame2.VerticalAnchor = 3: s.TextFrame2.WordWrap = 0: s.Rotation = 20
    s.SetShapesDefaultProperties: E "set"
    For Each k In Array(1, 9, 25, 18, 60, 183)
        Set s = ws.Shapes.AddShape(k, 100, 10, 60, 40): Look s, "kind " & k: W s.Rotation, s.TextFrame2.TextRange.Text
    Next
    Set s = ws.Shapes.AddTextbox(1, 200, 10, 60, 40): Look s, "text box"
    Set s = ws.Shapes.AddLabel(1, 200, 10, 60, 40): Look s, "label"
    Set s = ws.Shapes.AddLine(10, 100, 60, 120): Look s, "line"
    Set s = ws.Shapes.AddConnector(2, 10, 100, 60, 120): Look s, "connector"
    With ws.Shapes.BuildFreeform(0, 100, 100): .AddNodes 0, 0, 150, 100: .AddNodes 0, 0, 150, 150: Set s = .ConvertToShape: End With
    Look s, "open outline"
    With ws.Shapes.BuildFreeform(0, 100, 100): .AddNodes 0, 0, 150, 100: .AddNodes 0, 0, 150, 150: .AddNodes 0, 0, 100, 100: Set s = .ConvertToShape: End With
    Look s, "closed outline"
    Look wb.Worksheets.Add.Shapes.AddShape(1, 10, 10, 60, 40), "on another sheet"
    Set s = ws.Shapes.AddTextbox(1, 200, 10, 60, 40): s.Fill.ForeColor.RGB = 255: s.TextFrame2.TextRange.Font.Size = 30: s.SetShapesDefaultProperties: E "of a text box"
    Look ws.Shapes.AddTextbox(1, 200, 10, 60, 40), "text box": Look ws.Shapes.AddLabel(1, 200, 10, 60, 40), "label": Look ws.Shapes.AddShape(1, 200, 10, 60, 40), "shape"
    Set s = ws.Shapes.AddLine(10, 100, 60, 120): s.Line.Weight = 6: s.Line.ForeColor.RGB = 255: s.SetShapesDefaultProperties: E "of a line"
    Look ws.Shapes.AddLine(10, 100, 60, 120), "line": Look ws.Shapes.AddConnector(3, 10, 100, 60, 120), "connector": Look ws.Shapes.AddShape(1, 200, 10, 60, 40), "shape"
    Set s = ws.Shapes.AddShape(25, 10, 100, 60, 120): s.Line.Weight = 9: s.SetShapesDefaultProperties: E "of an arc"
    Look ws.Shapes.AddLine(10, 100, 60, 120), "line": Look ws.Shapes.AddShape(1, 200, 10, 60, 40), "shape": Look ws.Shapes.AddShape(25, 200, 10, 60, 40), "arc"
    Set s = ws.Shapes.Range(Array(1, 2)).Group: s.SetShapesDefaultProperties: E "of a group"
    Set s = ws.Shapes.Range(Array(2, 3)): s.SetShapesDefaultProperties: E "of two"
    Set s = ws.Shapes.AddChart2(201, 51, 300, 10, 200, 200): s.SetShapesDefaultProperties: E "of a chart"
    Set s = ws.Shapes.AddFormControl(0, 10, 10, 50, 20): s.SetShapesDefaultProperties: E "of a button"
    wb.Close False
    Defaults = Told()
End Function
