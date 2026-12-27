' Where the text of shapes lies on its sheet, line by line, how high lines are in fonts and at spacings, what the ends of paragraphs look like, and what a text tells whose letters look otherwise.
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

Private Function Box(ws As Object, left, top, width, height, words) As Object
    Set Box = ws.Shapes.AddTextbox(1, left, top, width, height)
    Box.TextFrame2.TextRange.Text = words
    Box.TextFrame2.TextRange.Font.Name = "Arial"
    Box.TextFrame2.TextRange.Font.Size = 12
End Function

Private Sub B(r As Object, what)
    Dim s
    On Error Resume Next
    s = Round(r.BoundLeft, 1) & " " & Round(r.BoundTop, 1) & " " & Round(r.BoundWidth, 1) & " " & Round(r.BoundHeight, 1)
    If Err.Number <> 0 Then s = "E" & Err.Number
    said = said & what & ": " & s & vbLf
    Err.Clear
End Sub

Private Sub Rb(r As Object, what)
    Dim x1 As Single, y1 As Single, x2 As Single, y2 As Single, x3 As Single, y3 As Single, x4 As Single, y4 As Single, s
    On Error Resume Next
    r.RotatedBounds x1, y1, x2, y2, x3, y3, x4, y4
    s = Round(x1, 1) & " " & Round(y1, 1) & "  " & Round(x2, 1) & " " & Round(y2, 1) & "  " & Round(x3, 1) & " " & Round(y3, 1) & "  " & Round(x4, 1) & " " & Round(y4, 1)
    If Err.Number <> 0 Then s = "E" & Err.Number
    said = said & what & ": " & s & vbLf
    Err.Clear
End Sub

Private Sub H(s As Object, what)
    Dim i As Long
    On Error Resume Next
    said = said & what & ":"
    For i = 1 To s.TextFrame2.TextRange.Lines.Count
        said = said & " " & Round(s.TextFrame2.TextRange.Lines(i).BoundTop - s.Top - 3.6, 1) & "/" & Round(s.TextFrame2.TextRange.Lines(i).BoundHeight, 1)
    Next
    said = said & " all " & Round(s.TextFrame2.TextRange.BoundHeight, 1) & vbLf
End Sub

Private Sub F(s As Object, first, count, name, size)
    s.TextFrame2.TextRange.Characters(first, count).Font.Name = name
    s.TextFrame2.TextRange.Characters(first, count).Font.Size = size
End Sub

Private Sub Li(r As Object, what)
    Dim i As Long, s
    On Error Resume Next
    s = r.Lines.Count
    If Err.Number <> 0 Then
        E "lines " & what
        Exit Sub
    End If
    For i = 1 To r.Lines.Count
        s = s & " " & r.Lines(i).Start & "+" & r.Lines(i).Length
    Next
    said = said & what & " " & s & vbLf
End Sub

Private Sub Sz(r As Object, what)
    Dim i As Long
    On Error Resume Next
    said = said & what & ":"
    For i = 1 To r.Characters.Count
        said = said & " " & r.Characters(i, 1).Font.Size
    Next
    said = said & ", runs"
    For i = 1 To r.Runs.Count
        said = said & " " & r.Runs(i).Start & "+" & r.Runs(i).Length
    Next
    said = said & ", all " & r.Font.Size & vbLf
End Sub

Public Function Bounds() As String
    Dim wb As Workbook, ws As Object, s As Object, r As Object, i
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set s = Box(ws, 100, 50, 160, 90, "First line" & vbCr & "Second paragraph that is long" & vbCr & "Third")
    Set r = s.TextFrame2.TextRange
    B r, "all": Rb r, "all, its corners"
    For i = 1 To 3
        B r.Paragraphs(i), "paragraph " & i
    Next
    For i = 1 To 4
        B r.Lines(i), "line " & i
    Next
    B r.Characters(1, 1), "F": B r.Characters(3, 3), "rst": B r.Words(2), "word": B r.Characters(1, r.Length), "all counted": B r.Characters(3, 0), "nothing": B r.Runs(1), "run"
    B r.Characters(8, 6), "over the end of a paragraph"
    r.ParagraphFormat.Alignment = 2: B r, "centered": B r.Paragraphs(1), "centered, first"
    r.ParagraphFormat.Alignment = 3: B r, "right": B r.Paragraphs(3), "right, last"
    r.ParagraphFormat.Alignment = 1: r.ParagraphFormat.FirstLineIndent = 12: r.ParagraphFormat.LeftIndent = 6: B r, "indented": B r.Paragraphs(2), "indented, second"
    r.ParagraphFormat.FirstLineIndent = 0: r.ParagraphFormat.LeftIndent = 0
    s.TextFrame2.VerticalAnchor = 3: B r, "in the middle": s.TextFrame2.VerticalAnchor = 4: B r, "at the bottom"
    s.TextFrame2.MarginLeft = 20: s.TextFrame2.MarginBottom = 0: B r, "margins"
    s.TextFrame2.VerticalAnchor = 1: s.Visible = False: B r, "hidden"
    s.TextFrame2.WordWrap = False: B r, "unwrapped"
    r.Text = "": B r, "empty"
    r.Text = "x" & vbCr: B r, "with an empty end": B r.Paragraphs(2), "the empty end"
    W r.MathZones.Count
    r.InsertChartField 1: E "field"
    r.BoundLeft = 3: E "set"
    Err.Clear
    wb.Close False
    Bounds = Told()
End Function

Public Function Turned() As String
    Dim wb As Workbook, ws As Object, s As Object, r As Object, i
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set s = Box(ws, 100, 150, 160, 90, "First line" & vbCr & "Second paragraph that is long" & vbCr & "Third")
    Set r = s.TextFrame2.TextRange
    For Each i In Array(30, 90, 180, 300)
        s.Rotation = i: B r, "turned by " & i: Rb r, "its corners": Rb r.Paragraphs(1), "the first paragraph's"
    Next
    s.Rotation = 0
    s.Flip 0: B r, "flipped across": Rb r, "its corners"
    s.Flip 1: B r, "flipped down, too": Rb r, "its corners"
    s.Rotation = 40: B r, "and turned": Rb r, "its corners"
    s.Rotation = 0: s.Flip 0: s.Flip 1
    For Each i In Array(2, 3, 5)
        s.TextFrame2.Orientation = i: B r, "orientation " & i: Rb r, "its corners"
    Next
    wb.Close False
    Turned = Told()
End Function

Public Function Heights() As String
    Dim wb As Workbook, ws As Object, s As Object, n, z
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set s = Box(ws, 20, 10, 230, 165, "name" & vbCr & "xb" & vbCr & "xc" & vbCr & "xd" & vbCr & "xe" & vbCr & "xf")
    For Each n In Array("Arial", "Calibri", "Times New Roman", "Verdana", "Segoe UI", "Cambria", "Georgia", "Courier New", "Tahoma")
        For Each z In Array(9, 12, 20)
            s.TextFrame2.TextRange.Paragraphs(1).Characters(1, s.TextFrame2.TextRange.Paragraphs(1).Length - 1).Text = "Top: " & n
            s.TextFrame2.TextRange.Font.Name = n: s.TextFrame2.TextRange.Font.Size = z
            B s.TextFrame2.TextRange, n & " " & z: B s.TextFrame2.TextRange.Paragraphs(2), "its second"
        Next
    Next
    wb.Close False
    Heights = Told()
End Function

Public Function Spacings() As String
    Dim wb As Workbook, ws As Object, s As Object, v
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set s = Box(ws, 100, 50, 260, 390, "abcd" & vbCr & "efgh" & vbCr & "ijkl")
    H s, "Arial"
    F s, 3, 1, "Segoe UI", 12: H s, "Segoe within"
    F s, 3, 1, "Segoe UI", 8: H s, "small Segoe within"
    F s, 3, 1, "Arial", 20: H s, "Arial of 20 within"
    F s, 3, 1, "Segoe UI", 20: H s, "Segoe of 20 within"
    F s, 3, 1, "Calibri", 12: H s, "Calibri within"
    F s, 3, 1, "Times New Roman", 14: H s, "Times of 14 within"
    F s, 3, 1, "Arial", 12
    F s, 5, 1, "Segoe UI", 12: H s, "end in Segoe"
    F s, 5, 1, "Segoe UI", 30: H s, "end in Segoe of 30"
    F s, 5, 1, "Arial", 12
    With s.TextFrame2.TextRange.ParagraphFormat
        For Each v In Array(0.5, 0.8, 0.9, 1.1, 1.5, 2, 3)
            .SpaceWithin = v: H s, "lines of " & v
        Next
        .LineRuleWithin = 0
        For Each v In Array(6, 10.4, 12, 13.8, 20, 30.5)
            .SpaceWithin = v: H s, "exactly " & v
        Next
        .LineRuleWithin = -1: .SpaceWithin = 1
        .LineRuleBefore = -1: .SpaceBefore = 0.5: H s, "half a line before"
        .SpaceBefore = 1: H s, "a line before"
        F s, 6, 4, "Arial", 20: H s, "a line before, the second of 20"
        F s, 6, 1, "Segoe UI", 12: H s, "and Segoe in front"
        .SpaceBefore = 0: .LineRuleAfter = -1: .SpaceAfter = 1: H s, "a line after"
        .SpaceAfter = 0: .LineRuleAfter = 0: .SpaceAfter = 7: .LineRuleBefore = 0: .SpaceBefore = 5: H s, "points before and after"
    End With
    s.Delete
    Set s = Box(ws, 100, 50, 260, 390, "abcd" & vbCr & vbCr & "ijkl"): H s, "empty between"
    F s, 6, 1, "Segoe UI", 20: H s, "empty between in Segoe of 20"
    Set s = Box(ws, 100, 50, 260, 390, "abcd" & vbVerticalTab & "ijkl"): H s, "break"
    F s, 5, 1, "Segoe UI", 20: H s, "break in Segoe of 20"
    wb.Close False
    Spacings = Told()
End Function

Public Function Lined() As String
    Dim wb As Workbook, ws As Object, s As Object, r As Object
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set s = Box(ws, 100, 50, 160, 90, "First line here" & vbCr & "Second paragraph that is long enough to wrap" & vbCr & "Third")
    Set r = s.TextFrame2.TextRange
    Li r, "all": Li r.Paragraphs(2), "second paragraph": Li r.Characters(20, 30), "from 20 on"
    r.Text = "abcd" & vbCr & vbCr & "ijkl": Li r, "empty between"
    r.Text = "abcd" & vbVerticalTab & "ijkl": Li r, "break"
    r.Text = "abcd" & vbCr: Li r, "empty end"
    r.Text = "": Li r, "nothing"
    r.Text = "one two three four five six seven eight nine ten": Li r, "one paragraph"
    W r.Lines(2).Text, r.Lines(1, 2).Length
    W r.Lines(3).Text: E "beyond": W r.Lines(0).Text: E "zero"
    r.Lines(2).Font.Bold = True: W r.Runs.Count, r.Runs(2).Text
    Set s = ws.Shapes.AddChart2(201, 51, 300, 10, 200, 200)
    s.Chart.HasTitle = True: s.Chart.ChartTitle.Text = "Some title": Li s.Chart.ChartTitle.Format.TextFrame2.TextRange, "title": B s.Chart.ChartTitle.Format.TextFrame2.TextRange, "title"
    wb.Close False
    Lined = Told()
End Function

Public Function Marks() As String
    Dim wb As Workbook, ws As Object, s As Object, r As Object
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set r = Box(ws, 100, 50, 260, 390, "ab" & vbCr & "cd" & vbCr & "ef").TextFrame2.TextRange: Sz r, "at first"
    r.Characters(3, 1).Font.Size = 30: Sz r, "end of 30"
    r.Font.Bold = True: Sz r, "all bold": W r.Characters(3, 1).Font.Bold
    r.Characters(3, 1).Text = "-": Sz r, "a line in its place"
    Set r = Box(ws, 100, 50, 260, 390, "ab" & vbCr & "cd" & vbCr & "ef").TextFrame2.TextRange
    r.Paragraphs(1).Font.Size = 30: Sz r, "paragraph of 30"
    r.Characters(1, 2).Font.Size = 20: Sz r, "letters of 20"
    r.Characters(3, 1).Font.Size = 9: r.Font.Size = 14: Sz r, "end of 9, all of 14"
    r.Characters(3, 1).Font.Size = 30: r.Characters(3, 1).Delete: Sz r, "end of 30 gone": W r.Text
    Set r = Box(ws, 100, 50, 260, 390, "ab" & vbCr & vbCr & "ef").TextFrame2.TextRange
    r.Characters(4, 1).Font.Size = 30: Sz r, "empty of 30"
    Set r = Box(ws, 100, 50, 260, 390, "ab").TextFrame2.TextRange
    r.InsertAfter(vbCr).Font.Size = 30: Sz r, "end put behind"
    r.InsertAfter "cd": Sz r, "letters behind it"
    Set r = Box(ws, 100, 50, 260, 390, "ab" & vbCr & "cd").TextFrame2.TextRange
    r.Characters(2, 1).Font.Size = 20: Sz r, "b of 20"
    r.Characters(2, 1).Text = "bcd": Sz r, "bcd in its place"
    r.Characters(3, 3).Font.Size = 25: Sz r, "c to the end of 25"
    wb.Close False
    Marks = Told()
End Function

Private Function Three(ws As Object) As Object
    Set Three = Box(ws, 100, 50, 260, 390, "ab" & vbCr & "cd" & vbCr & "ef").TextFrame2.TextRange
    Three.Characters(3, 1).Font.Size = 30
    Three.Paragraphs(2).Font.Size = 20
End Function

Public Function Written() As String
    Dim wb As Workbook, ws As Object, r As Object, i, k, v
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Sz Three(ws), "at first"
    For Each i In Array(Array(3, 1), Array(2, 2), Array(1, 3), Array(2, 3), Array(3, 2), Array(1, 6), Array(3, 4), Array(4, 3), Array(6, 3), Array(1, 8))
        For Each v In Array("x", "", "x" & vbCr & "y", "xy" & vbCr, vbCr, Empty)
            Set r = Three(ws)
            If IsEmpty(v) Then r.Characters(i(0), i(1)).Delete Else r.Characters(i(0), i(1)).Text = v
            Sz r, i(0) & "+" & i(1) & " = " & IIf(IsEmpty(v), "deleted", Replace(v, vbCr, "|")) & " """ & Replace(Replace(r.Text, vbCr, "|"), vbLf, "|") & """"
        Next
    Next
    For Each i In Array(Array(3, 1), Array(2, 2), Array(8, 1))
        Set r = Three(ws): r.Characters(i(0), i(1)).InsertAfter "xy": Sz r, "behind " & i(0) & "+" & i(1)
        Set r = Three(ws): r.Characters(i(0), i(1)).InsertBefore "xy": Sz r, "before " & i(0) & "+" & i(1)
    Next
    wb.Close False
    Written = Told()
End Function

Private Sub Fo(r As Object, what)
    On Error Resume Next
    With r.Font
        said = said & what & ": " & .Size & " " & .Bold & " " & .Italic & " " & .UnderlineStyle & " " & .Name & "/" & .NameAscii & " " & .Fill.ForeColor.RGB & " " & .Spacing & " " & .Kerning & " " & Round(.BaselineOffset, 2)
        said = said & " " & .Allcaps & " " & .Smallcaps & " " & .Caps & " " & .Strike & " " & .StrikeThrough & " " & .DoubleStrikeThrough & " " & .Superscript & " " & .Subscript & " " & .Highlight.RGB & " " & .Highlight.Type & vbLf
    End With
    E "looks"
End Sub

Public Function Mixed() As String
    Dim wb As Workbook, ws As Object, r As Object, u As Object
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set r = Box(ws, 100, 50, 260, 390, "ab" & vbCr & "cd" & vbCr & "ef").TextFrame2.TextRange: Fo r, "at first"
    With r.Characters(2, 1).Font
        .Size = 20: .Bold = True: .Italic = True: .UnderlineStyle = 2: .Name = "Calibri": .Fill.ForeColor.RGB = 255: .Spacing = 2: .Kerning = 12: .BaselineOffset = 0.3: .Allcaps = True: .Strike = 1: .Highlight.RGB = 65535
    End With
    Fo r, "with one otherwise": Fo r.Characters(2, 1), "that one": Fo r.Characters(2, 2), "with the end": Fo r.Paragraphs(1), "its paragraph": Fo r.Characters(2, 4), "from it on"
    Set u = Box(ws, 400, 50, 260, 390, "xy").TextFrame2.TextRange: u.Font.Size = 30: u.Font.Bold = True
    Fo ws.Shapes.Range(Array(1, 2)).TextFrame2.TextRange, "two shapes"
    Fo ws.Shapes.Range(Array(2, 1)).TextFrame2.TextRange, "the other way round"
    wb.Close False
    Mixed = Told()
End Function
