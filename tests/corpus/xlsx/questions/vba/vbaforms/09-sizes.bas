' Sizes that follow from what controls show: AutoSize, IntegralHeight, the insides of tabs, frames and dialogs.

'== Log
Option Explicit
Private log As String

' Notes a line.
Public Sub L(ParamArray what() As Variant)
    Dim i As Long
    For i = 0 To UBound(what)
        If i > 0 Then log = log & " "
        log = log & S(what(i))
    Next
    log = log & vbLf
End Sub

' A value as text, the same in every language: numbers with two digits at most and a point, truth as yes and no.
Public Function S(ByVal v As Variant) As String
    If IsNull(v) Then
        S = "Null"
    ElseIf IsEmpty(v) Then
        S = "Empty"
    ElseIf VarType(v) = vbBoolean Then
        S = IIf(v, "yes", "no")
    ElseIf VarType(v) = vbSingle Or VarType(v) = vbDouble Or VarType(v) = vbCurrency Then
        S = Trim$(Str$(Int(v * 100 + 0.5) / 100))
    ElseIf VarType(v) = vbDate Then
        S = Format$(v, "yyyy\-mm\-dd")
    ElseIf IsArray(v) Then
        S = "array"
    Else
        S = CStr(v)
    End If
End Function

' What was noted since the last time.
Public Function Logged() As String
    Logged = log
    log = ""
End Function

' The error there is, if there is one.
Public Sub Er(what As String)
    If Err.Number <> 0 Then L what, "error", Err.Number
    Err.Clear
End Sub

' Unloads all dialogs.
Public Sub Shut()
    Do While UserForms.Count > 0
        Unload UserForms(0)
    Loop
End Sub

' Begins anew.
Public Sub Away()
    Shut
    log = ""
End Sub

'== Sizes form
'= Caption="Sizes" Width=300 Height=240
'+ Label Lb 6 6 72 18 Caption="A label"
'+ CommandButton Bt 6 30 72 24 Caption="A button"
'+ CheckBox Ck 6 60 108 18 Caption="A box"
'+ OptionButton Op 6 84 108 18 Caption="An option"
'+ ToggleButton Tg 6 108 72 24 Caption="A toggle"
'+ TextBox Tx 120 6 72 18 Value="Some text"
'+ ComboBox Cb 120 30 72 18
'+ ListBox Li 120 54 100 60
'+ TabStrip Ts 6 140 120 60
'+ MultiPage Mp 132 120 120 72
'+ Frame Fr 6 204 100 30 Caption="A frame"
Option Explicit

'== Questions
Option Explicit

Private Sub Size(what As String, c As Object)
    L what, c.Left, c.Top, c.Width, c.Height
End Sub

Public Function Labels() As String
    Dim t As Variant
    Away
    With Sizes.Lb
        .WordWrap = False: .AutoSize = True: Size "one line", Sizes.Lb
        For Each t In Array("", "x", "Several words that need more room", "Two" & vbLf & "lines here", "WWWW", "iiii ", " a")
            .Caption = t: Size "'" & Replace(t, vbLf, "/") & "'", Sizes.Lb
        Next
        .SpecialEffect = 2: Size "sunken", Sizes.Lb
        .SpecialEffect = 0: .BorderStyle = 1: Size "border", Sizes.Lb
        .Font.Size = 14: Size "14", Sizes.Lb
        .Font.Bold = True: Size "bold", Sizes.Lb
        .Width = 100: Size "width set", Sizes.Lb
        .AutoSize = False: .Width = 100: Size "width set without", Sizes.Lb
        .AutoSize = True: Size "again", Sizes.Lb
        .BorderStyle = 0: .Font.Size = 8.25: .Font.Bold = False
        .AutoSize = False: .Width = 72: .WordWrap = True: .Caption = "Several words that need more room": .AutoSize = True: Size "wrapped", Sizes.Lb
        .Caption = "Short": Size "short", Sizes.Lb
        .Caption = "Several words that need more room": Size "long again", Sizes.Lb
        .Width = 120: Size "120 wide", Sizes.Lb
        .Caption = "Averyveryverylongwordwithoutanyblank and more": Size "long word", Sizes.Lb
        .Caption = "a" & vbCrLf & "b": Size "two short lines", Sizes.Lb
        .TextAlign = 2: .Caption = "Middle": Size "middle", Sizes.Lb
        .TextAlign = 3: .WordWrap = False: .Caption = "Right and longer": Size "right", Sizes.Lb
    End With
    Shut
    Labels = Logged()
End Function

Private Sub Several(c As Object)
    Dim t As Variant
    c.AutoSize = True: Size c.Name, c
    c.WordWrap = False: Size "not wrapped", c
    For Each t In Array("", "x", "Several words that need more room", "Two" & vbLf & "lines")
        c.Caption = t: Size "'" & Replace(t, vbLf, "/") & "'", c
    Next
    c.AutoSize = False: c.Width = 72: c.WordWrap = True: c.Caption = "Several words that need more room": c.AutoSize = True: Size "wrapped", c
    c.Font.Size = 12: Size "12", c
End Sub

Public Function Buttons() As String
    Away
    Several Sizes.Bt
    Several Sizes.Ck
    Several Sizes.Op
    Several Sizes.Tg
    Shut
    Buttons = Logged()
End Function

Public Function Texts() As String
    Dim h As Variant
    Away
    With Sizes.Tx
        .AutoSize = True: Size "sized", Sizes.Tx
        .Text = "Some more text than before": Size "longer", Sizes.Tx
        .Text = "": Size "empty", Sizes.Tx
        .Font.Size = 14: Size "14", Sizes.Tx
        .Text = "ABC": Size "ABC", Sizes.Tx
        .Font.Size = 8.25: .SelectionMargin = False: Size "no margin", Sizes.Tx
        .SpecialEffect = 0: Size "flat", Sizes.Tx
        .BorderStyle = 1: Size "line", Sizes.Tx
        .MultiLine = True: .WordWrap = False: .Text = "Some" & vbCrLf & "lines of text" & vbCrLf & "in it": Size "lines", Sizes.Tx
        .AutoSize = False: .WordWrap = True: .Width = 72: .Text = "Words that are broken into several lines of it": .AutoSize = True: Size "wrapped", Sizes.Tx
        .AutoSize = False: .SpecialEffect = 2: .SelectionMargin = True
        For Each h In Array(10, 18, 20, 30, 33, 40, 41, 42, 60)
            .Height = h: Size "height " & S(h), Sizes.Tx
        Next
        .IntegralHeight = False
        For Each h In Array(10, 30, 41)
            .Height = h: Size "any height " & S(h), Sizes.Tx
        Next
        .IntegralHeight = True: Size "integral", Sizes.Tx
        .MultiLine = False: .Height = 41: Size "one line", Sizes.Tx
    End With
    With Sizes.Cb
        .AutoSize = True: Size "combo", Sizes.Cb
        .Text = "Some more text than before": Size "longer", Sizes.Cb
        .Font.Size = 14: Size "14", Sizes.Cb
    End With
    Shut
    Texts = Logged()
End Function

Public Function Heights() As String
    Dim h As Variant, i As Long
    Away
    With Sizes.Li
        Size "list", Sizes.Li
        For Each h In Array(10, 18, 20, 30, 33, 40, 41, 42, 43, 60, 100)
            .Height = h: Size "height " & S(h), Sizes.Li
        Next
        .Font.Size = 12: Size "12", Sizes.Li
        .Height = 60: Size "60", Sizes.Li
        .Font.Size = 8.25: .ListStyle = 1: Size "options", Sizes.Li
        .Height = 60: Size "60", Sizes.Li
        .ListStyle = 0: .ColumnHeads = True: Size "heads", Sizes.Li
        .Height = 60: Size "60", Sizes.Li
        .ColumnHeads = False: .SpecialEffect = 0: .Height = 60: Size "flat", Sizes.Li
        .BorderStyle = 1: .Height = 60: Size "line", Sizes.Li
        For i = 1 To 20: .AddItem "Row " & i: Next
        Size "filled", Sizes.Li
        .Width = 50: Size "narrow", Sizes.Li
        .Height = 60: Size "60", Sizes.Li
        .IntegralHeight = False: .Height = 50: Size "50", Sizes.Li
    End With
    Shut
    Heights = Logged()
End Function

Private Sub Client(what As String, c As Object)
    L what, c.ClientLeft, c.ClientTop, c.ClientWidth, c.ClientHeight
End Sub

Public Function Insides() As String
    Dim i As Long, s As Variant
    Away
    With Sizes.Ts
        Client "tabs", Sizes.Ts
        For i = 1 To 3: .TabOrientation = i: Client "side " & i, Sizes.Ts: Next
        .TabOrientation = 0: .Style = 1: Client "buttons", Sizes.Ts
        For i = 1 To 3: .TabOrientation = i: Client "side " & i, Sizes.Ts: Next
        .TabOrientation = 0: .Style = 2: Client "none", Sizes.Ts
        .Style = 0: .Font.Size = 14: Client "14", Sizes.Ts
        .TabFixedHeight = 30: Client "fixed", Sizes.Ts
        .TabFixedHeight = 0: .Font.Size = 8.25
        For i = 1 To 6: .Tabs.Add , "Another tab " & i: Next
        Client "eight", Sizes.Ts
        .MultiRow = True: Client "rows", Sizes.Ts
        .TabFixedWidth = 60: Client "wide", Sizes.Ts
    End With
    With Sizes.Mp
        L .Pages(0).InsideWidth, .Pages(0).InsideHeight
        .Style = 2: L .Pages(0).InsideWidth, .Pages(0).InsideHeight
        .Style = 1: L .Pages(0).InsideWidth, .Pages(0).InsideHeight
        .Style = 0: .Pages(0).ScrollBars = 3: L .Pages(0).InsideWidth, .Pages(0).InsideHeight
    End With
    With Sizes.Fr
        For Each s In Array(3, 0, 1, 2, 6)
            .SpecialEffect = s: L "effect", s, .InsideWidth, .InsideHeight
        Next
        .BorderStyle = 1: L "line", .InsideWidth, .InsideHeight
        .Caption = "": L "no caption", .InsideWidth, .InsideHeight
        .SpecialEffect = 3: L "etched", .InsideWidth, .InsideHeight
        .Caption = "Big": .Font.Size = 16: L "big", .InsideWidth, .InsideHeight
        .ScrollBars = 3: L "bars", .InsideWidth, .InsideHeight
        .KeepScrollBarsVisible = 0: L "none needed", .InsideWidth, .InsideHeight
        .ScrollHeight = 500: L "one needed", .InsideWidth, .InsideHeight
    End With
    With Sizes.Ts
        Do While .Tabs.Count > 2: .Tabs.Remove 2: Loop
        .MultiRow = False: .TabFixedWidth = 0: .Width = 200: .Height = 150
        For i = 0 To 3
            .TabOrientation = i
            .Style = 0: .Font.Size = 8.25
            .Tabs(0).Caption = "A caption that is much longer": Client "long " & i, Sizes.Ts
            .Style = 1: Client "long buttons " & i, Sizes.Ts
            .Style = 0: .Font.Size = 14: Client "14 " & i, Sizes.Ts
            .TabFixedWidth = 40: .TabFixedHeight = 25: Client "fixed " & i, Sizes.Ts
            .TabFixedWidth = 0: .TabFixedHeight = 0: .Tabs(0).Caption = "": Client "short " & i, Sizes.Ts
        Next
    End With
    L "dialog", Sizes.InsideWidth, Sizes.InsideHeight
    Sizes.SpecialEffect = 1: L "raised", Sizes.InsideWidth, Sizes.InsideHeight
    Sizes.SpecialEffect = 0: Sizes.BorderStyle = 1: L "line", Sizes.InsideWidth, Sizes.InsideHeight
    Sizes.ScrollBars = 2: L "bar", Sizes.InsideWidth, Sizes.InsideHeight
    Shut
    Insides = Logged()
End Function
