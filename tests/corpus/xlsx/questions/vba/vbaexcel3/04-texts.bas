' Texts in shapes: TextFrame with its Characters, TextFrame2 with the texts of Office.
Option Explicit

Private Function One(ws As Worksheet, Optional kind As Long = 1) As Shape
    Set ws = Fresh
    Set One = ws.Shapes.AddShape(kind, 10, 10, 120, 80)
End Function

Private Sub Letters(f As Object)
    Q f, "Name", "Size", "Bold", "Italic", "Underline", "Strikethrough", "Subscript", "Superscript", "Color", "ColorIndex", "ThemeColor", "TintAndShade", "FontStyle", "Background", "ThemeFont"
End Sub

Private Sub Letters2(f As Object)
    Q f, "Name", "Size", "Bold", "Italic", "UnderlineStyle", "Strike", "StrikeThrough", "DoubleStrikeThrough", "Caps", "Allcaps", "Smallcaps", "BaselineOffset", "Subscript", "Superscript", "Spacing", "Kerning"
    Q f, "NameAscii", "NameFarEast", "NameComplexScript", "NameOther", "Embedded", "Embeddable", "AutorotateNumbers", "Equalize", "SoftEdgeFormat", "WordArtformat"
    Q f.Fill.ForeColor, "RGB", "Type", "ObjectThemeColor"
End Sub

Private Sub Lines2(f As Object)
    Q f, "Alignment", "FirstLineIndent", "LeftIndent", "RightIndent", "IndentLevel", "SpaceBefore", "SpaceAfter", "SpaceWithin", "LineRuleBefore", "LineRuleAfter", "LineRuleWithin", "TextDirection", "WordWrap", "HangingPunctuation", "FarEastLineBreakLevel", "BaselineAlignment"
End Sub

Function Frame() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set s = One(ws)
    Q s.TextFrame, "MarginLeft", "MarginTop", "MarginRight", "MarginBottom", "AutoMargins", "Orientation", "HorizontalAlignment", "VerticalAlignment", "AutoSize", "ReadingOrder", "VerticalOverflow", "HorizontalOverflow"
    P s.TextFrame.Characters.Text
    P s.TextFrame.Characters.Count
    s.TextFrame.Characters.Text = "Hello World"
    P s.TextFrame.Characters.Text
    P s.TextFrame.Characters.Count
    P s.TextFrame.Characters(1, 5).Text
    P s.TextFrame.Characters(7).Text
    P s.TextFrame.Characters(20, 3).Text
    P s.TextFrame.Characters(0, 3).Text
    Letters s.TextFrame.Characters.Font
    s.TextFrame.Characters(1, 5).Font.Bold = True
    s.TextFrame.Characters(1, 5).Font.Color = RGB(255, 0, 0)
    Letters s.TextFrame.Characters.Font
    Letters s.TextFrame.Characters(1, 5).Font
    Letters s.TextFrame.Characters(7, 5).Font
    s.TextFrame.Characters(7, 5).Text = "Moon and more"
    P s.TextFrame.Characters.Text
    s.TextFrame.Characters(1, 0).Insert "Oh "
    P s.TextFrame.Characters.Text
    s.TextFrame.Characters(1, 3).Delete
    P s.TextFrame.Characters.Text
    s.TextFrame.HorizontalAlignment = xlHAlignCenter
    s.TextFrame.VerticalAlignment = xlVAlignCenter
    s.TextFrame.MarginLeft = 10
    s.TextFrame.AutoSize = True
    Q s.TextFrame, "MarginLeft", "MarginTop", "MarginRight", "MarginBottom", "AutoMargins", "Orientation", "HorizontalAlignment", "VerticalAlignment", "AutoSize", "ReadingOrder", "VerticalOverflow", "HorizontalOverflow"
    s.TextFrame.AutoSize = False
    s.TextFrame.Orientation = msoTextOrientationUpward
    P s.TextFrame.Orientation
    s.TextFrame.HorizontalAlignment = 77: Er
    s.TextFrame.HorizontalAlignment = xlHAlignJustify
    P s.TextFrame.HorizontalAlignment
    s.TextFrame.VerticalAlignment = xlVAlignJustify: Er
    P s.TextFrame.VerticalAlignment
    s.TextFrame.AutoMargins = True
    P s.TextFrame.MarginLeft
    P s.TextFrame.AutoMargins
    Frame = Done()
End Function

Function Breaks() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set s = One(ws)
    s.TextFrame.Characters.Text = "One" & vbLf & "Two" & vbCr & "Three" & vbCrLf & "Four"
    P s.TextFrame.Characters.Text
    P s.TextFrame.Characters.Count
    P s.TextFrame2.TextRange.Text
    P s.TextFrame2.TextRange.Paragraphs.Count
    s.TextFrame2.TextRange.Text = "One" & vbLf & "Two" & vbCr & "Three" & vbCrLf & "Four" & Chr(11) & "Five"
    P s.TextFrame2.TextRange.Text
    P s.TextFrame2.TextRange.Paragraphs.Count
    P s.TextFrame2.TextRange.Length
    P s.TextFrame.Characters.Text
    P s.TextFrame2.TextRange.Paragraphs(2).Text
    P s.TextFrame2.TextRange.Paragraphs(2, 2).Text
    P s.TextFrame2.TextRange.Paragraphs(9).Text
    P s.TextFrame2.TextRange.Characters(3, 4).Text
    P s.TextFrame2.TextRange.Words(2).Text
    P s.TextFrame2.TextRange.Words.Count
    P s.TextFrame2.TextRange.Runs.Count
    P s.TextFrame2.TextRange.Sentences.Count
    P s.TextFrame2.TextRange.Lines.Count
    P s.TextFrame2.TextRange.Paragraphs(3).Start
    P s.TextFrame2.TextRange.Paragraphs(3).Length
    Breaks = Done()
End Function

Function Frame2() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set s = One(ws)
    Q s.TextFrame2, "MarginLeft", "MarginTop", "MarginRight", "MarginBottom", "Orientation", "HorizontalAnchor", "VerticalAnchor", "PathFormat", "WarpFormat", "WordArtformat", "WordWrap", "AutoSize", "HasText", "NoTextRotation"
    P s.TextFrame2.HasText
    s.TextFrame2.TextRange.Text = "Some text here"
    P s.TextFrame2.HasText
    Letters2 s.TextFrame2.TextRange.Font
    Lines2 s.TextFrame2.TextRange.ParagraphFormat
    s.TextFrame2.VerticalAnchor = msoAnchorMiddle
    s.TextFrame2.HorizontalAnchor = msoAnchorCenter
    s.TextFrame2.MarginLeft = 0
    s.TextFrame2.MarginTop = 1.5
    s.TextFrame2.WordWrap = msoFalse
    s.TextFrame2.AutoSize = msoAutoSizeShapeToFitText
    Q s.TextFrame2, "MarginLeft", "MarginTop", "MarginRight", "MarginBottom", "Orientation", "HorizontalAnchor", "VerticalAnchor", "PathFormat", "WarpFormat", "WordArtformat", "WordWrap", "AutoSize", "HasText", "NoTextRotation"
    s.TextFrame2.AutoSize = msoAutoSizeTextToFitShape
    P s.TextFrame2.AutoSize
    s.TextFrame2.AutoSize = msoAutoSizeNone
    P s.TextFrame2.AutoSize
    s.TextFrame2.Orientation = msoTextOrientationVerticalFarEast
    P s.TextFrame2.Orientation
    s.TextFrame2.Orientation = msoTextOrientationDownward
    P s.TextFrame2.Orientation
    s.TextFrame2.VerticalAnchor = 9: Er
    s.TextFrame2.MarginLeft = -3: Er
    P s.TextFrame2.MarginLeft
    s.TextFrame2.NoTextRotation = msoTrue
    P s.TextFrame2.NoTextRotation
    s.TextFrame2.WarpFormat = msoWarpFormat5: Er
    P s.TextFrame2.WarpFormat
    P s.TextFrame2.PathFormat
    s.TextFrame2.PathFormat = msoPathType2: Er
    P s.TextFrame2.PathFormat
    s.TextFrame2.Column.Number = 2
    s.TextFrame2.Column.Spacing = 7
    Q s.TextFrame2.Column, "Number", "Spacing", "TextDirection"
    s.TextFrame2.DeleteText
    P s.TextFrame2.HasText
    P s.TextFrame2.TextRange.Text
    Frame2 = Done()
End Function

Function Letters3() As String
    Dim ws As Worksheet, s As Shape, i As Long
    On Error Resume Next
    Set s = One(ws)
    s.TextFrame2.TextRange.Text = "Some text here"
    With s.TextFrame2.TextRange.Font
        .Bold = msoTrue
        .Italic = msoTrue
        .Size = 18
        .Name = "Arial"
        .UnderlineStyle = msoUnderlineSingleLine
        .Strike = msoSingleStrike
        .Fill.ForeColor.RGB = RGB(0, 0, 200)
        .Spacing = 2
        .Kerning = 12
        .Caps = msoSmallCaps
    End With
    Letters2 s.TextFrame2.TextRange.Font
    s.TextFrame2.TextRange.Characters(6, 4).Font.Bold = msoFalse
    s.TextFrame2.TextRange.Characters(6, 4).Font.Size = 9.5
    s.TextFrame2.TextRange.Characters(6, 4).Font.Fill.ForeColor.ObjectThemeColor = msoThemeColorAccent2
    Letters2 s.TextFrame2.TextRange.Font
    Letters2 s.TextFrame2.TextRange.Characters(6, 4).Font
    P s.TextFrame2.TextRange.Runs.Count
    For i = 1 To s.TextFrame2.TextRange.Runs.Count
        Ps s.TextFrame2.TextRange.Runs(i).Text, s.TextFrame2.TextRange.Runs(i).Start, s.TextFrame2.TextRange.Runs(i).Length
    Next
    For i = 0 To 18
        s.TextFrame2.TextRange.Font.UnderlineStyle = i
        If Err.Number <> 0 Then T i & " E" & Err.Number Else P s.TextFrame2.TextRange.Font.UnderlineStyle
        Err.Clear
    Next
    With s.TextFrame2.TextRange.Font
        .Superscript = msoTrue: Ps .Superscript, .Subscript, .BaselineOffset
        .Subscript = msoTrue: Ps .Superscript, .Subscript, .BaselineOffset
        .BaselineOffset = 0.5: Ps .Superscript, .Subscript, .BaselineOffset
        .BaselineOffset = 0: Ps .Superscript, .Subscript, .BaselineOffset
        .Strike = msoDoubleStrike: Ps .Strike, .StrikeThrough, .DoubleStrikeThrough
        .StrikeThrough = msoTrue: Ps .Strike, .StrikeThrough, .DoubleStrikeThrough
        .StrikeThrough = msoFalse: Ps .Strike, .StrikeThrough, .DoubleStrikeThrough
        .Allcaps = msoTrue: Ps .Caps, .Allcaps, .Smallcaps
        .Smallcaps = msoTrue: Ps .Caps, .Allcaps, .Smallcaps
        .Smallcaps = msoFalse: Ps .Caps, .Allcaps, .Smallcaps
        .Highlight.RGB = RGB(255, 255, 0): Er: P .Highlight.RGB: Er
        .UnderlineColor.RGB = RGB(255, 0, 0): Er: P .UnderlineColor.RGB: Er
        .Line.Visible = msoTrue: Er: Q .Line, "Visible", "Weight"
        .Shadow.Visible = msoTrue: Er: Q .Shadow, "Visible", "Blur", "OffsetX", "OffsetY"
        .Glow.Radius = 5: Er: P .Glow.Radius
        .Reflection.Type = msoReflectionType1: Er: P .Reflection.Type
        .Size = 0: Er: P .Size
        .Size = 500: Er: P .Size
        .Size = 5000: Er: P .Size
        .Name = "+mn-lt": P .Name
        .Name = "": Er: P .Name
    End With
    Letters3 = Done()
End Function

Function Paragraphs() As String
    Dim ws As Worksheet, s As Shape, i As Long, r As Object, b As Object
    On Error Resume Next
    Set s = One(ws)
    s.TextFrame2.TextRange.Text = "First" & vbCr & "Second" & vbCr & "Third"
    With s.TextFrame2.TextRange.Paragraphs(2).ParagraphFormat
        .Alignment = msoAlignRight
        .SpaceBefore = 6
        .SpaceAfter = 3
        .SpaceWithin = 1.5
        .LeftIndent = 18
        .FirstLineIndent = -9
        .IndentLevel = 2
    End With
    Lines2 s.TextFrame2.TextRange.Paragraphs(1).ParagraphFormat
    Lines2 s.TextFrame2.TextRange.Paragraphs(2).ParagraphFormat
    Lines2 s.TextFrame2.TextRange.ParagraphFormat
    For i = 1 To 9
        s.TextFrame2.TextRange.Paragraphs(1).ParagraphFormat.Alignment = i
        If Err.Number <> 0 Then T i & " E" & Err.Number Else P s.TextFrame2.TextRange.Paragraphs(1).ParagraphFormat.Alignment
        Err.Clear
    Next
    With s.TextFrame2.TextRange.Paragraphs(3).ParagraphFormat
        .LineRuleWithin = msoFalse
        .SpaceWithin = 20
        Ps .LineRuleWithin, .SpaceWithin
        .LineRuleWithin = msoTrue
        Ps .LineRuleWithin, .SpaceWithin
        .LineRuleBefore = msoTrue
        .SpaceBefore = 0.5
        Ps .LineRuleBefore, .SpaceBefore
    End With
    Set b = s.TextFrame2.TextRange.Paragraphs(1).ParagraphFormat.Bullet
    Q b, "Visible", "Type", "Style", "Character", "StartValue", "Number", "RelativeSize", "UseTextColor", "UseTextFont"
    b.Visible = msoTrue
    Q b, "Visible", "Type", "Style", "Character", "StartValue", "Number", "RelativeSize", "UseTextColor", "UseTextFont"
    b.Character = 8226
    b.RelativeSize = 0.8
    b.Font.Name = "Arial"
    b.Font.Fill.ForeColor.RGB = vbRed
    Q b, "Visible", "Type", "Style", "Character", "StartValue", "Number", "RelativeSize", "UseTextColor", "UseTextFont"
    P b.Font.Name
    b.Type = msoBulletNumbered
    b.Style = msoBulletArabicParenRight
    b.StartValue = 4
    Q b, "Visible", "Type", "Style", "Character", "StartValue", "Number", "RelativeSize", "UseTextColor", "UseTextFont"
    b.Visible = msoFalse
    Q b, "Visible", "Type", "Style", "Character", "StartValue", "Number", "RelativeSize", "UseTextColor", "UseTextFont"
    With s.TextFrame2.TextRange.Paragraphs(1).ParagraphFormat.TabStops
        P .Count
        P .DefaultSpacing
        .Add msoTabStopLeft, 30
        .Add msoTabStopRight, 90
        P .Count
        Ps .Item(1).Position, .Item(1).Type
        Ps .Item(2).Position, .Item(2).Type
        .Item(1).Clear
        P .Count
    End With
    Q s.TextFrame2.Ruler.Levels.Item(1), "FirstMargin", "LeftMargin"
    P s.TextFrame2.Ruler.Levels.Count
    P s.TextFrame2.Ruler.TabStops.Count
    Paragraphs = Done()
End Function

Function Pieces() As String
    Dim ws As Worksheet, s As Shape, i As Long, r As Object
    On Error Resume Next
    Set s = One(ws)
    s.TextFrame2.TextRange.Text = "The quick brown fox. It jumps! Over the lazy dog"
    P s.TextFrame2.TextRange.Words.Count
    For i = 1 To s.TextFrame2.TextRange.Words.Count
        P s.TextFrame2.TextRange.Words(i).Text
    Next
    For i = 1 To s.TextFrame2.TextRange.Sentences.Count
        P s.TextFrame2.TextRange.Sentences(i).Text
    Next
    Set r = s.TextFrame2.TextRange.Find("fox")
    Ps r.Text, r.Start, r.Length
    Set r = s.TextFrame2.TextRange.Find("FOX", , msoTrue)
    P r Is Nothing: Er
    P r.Text: Er
    Set r = s.TextFrame2.TextRange.Replace("quick", "slow")
    P r.Text: Er
    P s.TextFrame2.TextRange.Text
    Set r = s.TextFrame2.TextRange.InsertAfter(" - end")
    Ps r.Text, r.Start, r.Length
    Set r = s.TextFrame2.TextRange.InsertBefore("Start: ")
    Ps r.Text, r.Start, r.Length
    P s.TextFrame2.TextRange.Text
    s.TextFrame2.TextRange.Characters(1, 7).Delete
    P s.TextFrame2.TextRange.Text
    s.TextFrame2.TextRange.ChangeCase msoCaseUpper
    P s.TextFrame2.TextRange.Text
    s.TextFrame2.TextRange.ChangeCase msoCaseTitle
    P s.TextFrame2.TextRange.Text
    s.TextFrame2.TextRange.ChangeCase msoCaseSentence
    P s.TextFrame2.TextRange.Text
    s.TextFrame2.TextRange.ChangeCase msoCaseToggle
    P s.TextFrame2.TextRange.Text
    s.TextFrame2.TextRange.ChangeCase msoCaseLower
    P s.TextFrame2.TextRange.Text
    s.TextFrame2.TextRange.AddPeriods
    P s.TextFrame2.TextRange.Text
    s.TextFrame2.TextRange.RemovePeriods
    P s.TextFrame2.TextRange.Text
    s.TextFrame2.TextRange.Text = "  padded  "
    P s.TextFrame2.TextRange.TrimText.Text
    P s.TextFrame2.TextRange.Characters(1, 100).Length
    P s.TextFrame2.TextRange.Characters(100, 1).Length
    P s.TextFrame2.TextRange.Characters(100, 1).Start
    P s.TextFrame2.TextRange.Characters.Count
    P s.TextFrame2.TextRange.LanguageID
    P TypeName(s.TextFrame2.TextRange)
    P TypeName(s.TextFrame2.TextRange.Font)
    P TypeName(s.TextFrame2.TextRange.ParagraphFormat)
    P TypeName(s.TextFrame2.Parent)
    P TypeName(s.TextFrame2.TextRange.Parent)
    P TypeName(s.TextFrame.Parent)
    P TypeName(s.TextFrame.Characters)
    P TypeName(s.TextFrame.Characters.Parent)
    P TypeName(s.TextFrame.Characters.Font)
    P TypeName(s.TextFrame.Characters.Font.Parent)
    Q s.TextFrame2.TextRange, "Start", "Length", "Count"
    Pieces = Done()
End Function

Function Box() As String
    Dim ws As Worksheet, s As Shape
    On Error Resume Next
    Set ws = Fresh
    Set s = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, 10, 10, 100, 40)
    s.TextFrame.Characters.Text = "In a box"
    Letters s.TextFrame.Characters.Font
    Q s.TextFrame, "MarginLeft", "MarginTop", "MarginRight", "MarginBottom", "AutoMargins", "Orientation", "HorizontalAlignment", "VerticalAlignment", "AutoSize", "ReadingOrder", "VerticalOverflow", "HorizontalOverflow"
    Q s.TextFrame2, "MarginLeft", "MarginTop", "HorizontalAnchor", "VerticalAnchor", "WordWrap", "AutoSize", "HasText"
    s.TextFrame.Characters.Font.Name = "Courier New"
    s.TextFrame.Characters.Font.Size = 14
    s.TextFrame.Characters.Font.ColorIndex = 3
    s.TextFrame.Characters(1, 2).Font.Underline = xlUnderlineStyleSingle
    s.TextFrame.Characters(4, 1).Font.Italic = True
    Letters s.TextFrame.Characters.Font
    Letters s.TextFrame.Characters(1, 1).Font
    Letters s.TextFrame.Characters(4, 1).Font
    s.TextFrame.Characters(1, 2).Font.Superscript = True
    Letters s.TextFrame.Characters(1, 1).Font
    s.TextFrame.Characters(1, 2).Font.ThemeColor = xlThemeColorAccent2
    Letters s.TextFrame.Characters(1, 1).Font
    s.TextFrame.Characters(1, 2).Font.TintAndShade = 0.4
    Letters s.TextFrame.Characters(1, 1).Font
    s.TextFrame.Characters(1, 2).Font.FontStyle = "Bold Italic"
    Letters s.TextFrame.Characters(1, 1).Font
    Set s = ws.Shapes.AddTextbox(msoTextOrientationVertical, 10, 60, 40, 100)
    P s.TextFrame.Orientation
    Set s = ws.Shapes.AddTextbox(msoTextOrientationDownward, 10, 60, 40, 100)
    P s.TextFrame.Orientation
    Set s = ws.Shapes.AddTextbox(msoTextOrientationUpward, 10, 60, 40, 100)
    P s.TextFrame.Orientation
    Set s = ws.Shapes.AddLabel(msoTextOrientationHorizontal, 10, 60, 40, 100)
    s.TextFrame.Characters.Text = "Label"
    Letters s.TextFrame.Characters.Font
    Q s.TextFrame, "AutoSize", "HorizontalAlignment", "VerticalAlignment"
    Set s = ws.Shapes.AddLine(10, 60, 40, 100)
    P s.TextFrame.Characters.Text: Er
    s.TextFrame.Characters.Text = "On a line": Er
    P s.TextFrame2.HasText: Er
    s.TextFrame2.TextRange.Text = "x": Er
    Box = Done()
End Function
