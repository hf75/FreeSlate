' What controls and dialogs have when they are new, and what their properties make of values.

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

'== Empty0 form
'= Caption="Empty" Width=200 Height=150
Option Explicit

'== Questions
Option Explicit

Private Sub Tell(c As Object, names As String)
    Dim n As Variant, v As Variant, line As String
    On Error Resume Next
    For Each n In Split(names, " ")
        Err.Clear
        v = Empty
        If IsObject(CallByName(c, n, VbGet)) Then Set v = CallByName(c, n, VbGet) Else v = CallByName(c, n, VbGet)
        If Err.Number <> 0 Then
            L n & ": error", Err.Number
        ElseIf IsObject(v) Then
            If v Is Nothing Then L n & ": Nothing" Else L n & ":", TypeName(v)
        Else
            L n & ":", TypeName(v), v
        End If
    Next
    Err.Clear
End Sub

Private Sub Tries(c As Object, n As String, ParamArray values() As Variant)
    Dim v As Variant, before As Variant, now As Variant, line As String
    On Error Resume Next
    before = CallByName(c, n, VbGet)
    For Each v In values
        Err.Clear
        line = line & "  " & IIf(VarType(v) = vbString, "'" & v & "'", S(v)) & ">"
        CallByName c, n, VbLet, v
        If Err.Number <> 0 Then
            line = line & "E" & Err.Number
        Else
            now = CallByName(c, n, VbGet)
            line = line & S(now)
        End If
    Next
    Err.Clear
    CallByName c, n, VbLet, before
    L n & line
    Err.Clear
End Sub

Public Function LabelHas() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.Label.1")
    L TypeName(c), c.Name
    Tell c, "AutoSize BackColor BackStyle BorderColor BorderStyle Caption Enabled Font FontItalic FontBold FontName FontSize FontStrikethru FontUnderline ForeColor MouseIcon MousePointer Picture PicturePosition SpecialEffect TextAlign WordWrap Accelerator FontWeight"
    Tell c, "Cancel ControlSource ControlTipText Default Height HelpContextID LayoutEffect Left Name Parent RowSource TabIndex TabStop Tag Top Visible Width BoundValue"
    Shut
    LabelHas = Logged()
End Function

Public Function LabelTakes() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.Label.1")
    Tries c, "AutoSize", True, False, 5, "True", "x", Null
    Tries c, "BackColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "BackStyle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "BorderColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "BorderStyle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Caption", "a", "abc", 5, "", Null
    Tries c, "Enabled", True, False, 5, "True", "x", Null
    Tries c, "FontItalic", True, False, 5, "True", "x", Null
    Tries c, "FontBold", True, False, 5, "True", "x", Null
    Tries c, "FontName", "a", "abc", 5, "", Null
    Tries c, "FontSize", 10, 8.3, 0, -1, 1000, "9", "x"
    Tries c, "FontStrikethru", True, False, 5, "True", "x", Null
    Tries c, "FontUnderline", True, False, 5, "True", "x", Null
    Tries c, "ForeColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "MousePointer", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "PicturePosition", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "SpecialEffect", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "TextAlign", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "WordWrap", True, False, 5, "True", "x", Null
    Tries c, "Accelerator", "a", "abc", 5, "", Null
    Tries c, "FontWeight", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Shut
    LabelTakes = Logged()
End Function

Public Function CommandButtonHas() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.CommandButton.1")
    L TypeName(c), c.Name
    Tell c, "AutoSize BackColor BackStyle Caption Enabled Font FontBold FontItalic FontName FontSize FontStrikethru FontUnderline ForeColor TakeFocusOnClick Locked MouseIcon MousePointer Picture PicturePosition Accelerator WordWrap Value FontWeight"
    Tell c, "Cancel ControlSource ControlTipText Default Height HelpContextID LayoutEffect Left Name Parent RowSource TabIndex TabStop Tag Top Visible Width BoundValue"
    Shut
    CommandButtonHas = Logged()
End Function

Public Function CommandButtonTakes() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.CommandButton.1")
    Tries c, "AutoSize", True, False, 5, "True", "x", Null
    Tries c, "BackColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "BackStyle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Caption", "a", "abc", 5, "", Null
    Tries c, "Enabled", True, False, 5, "True", "x", Null
    Tries c, "FontBold", True, False, 5, "True", "x", Null
    Tries c, "FontItalic", True, False, 5, "True", "x", Null
    Tries c, "FontName", "a", "abc", 5, "", Null
    Tries c, "FontSize", 10, 8.3, 0, -1, 1000, "9", "x"
    Tries c, "FontStrikethru", True, False, 5, "True", "x", Null
    Tries c, "FontUnderline", True, False, 5, "True", "x", Null
    Tries c, "ForeColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "TakeFocusOnClick", True, False, 5, "True", "x", Null
    Tries c, "Locked", True, False, 5, "True", "x", Null
    Tries c, "MousePointer", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "PicturePosition", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Accelerator", "a", "abc", 5, "", Null
    Tries c, "WordWrap", True, False, 5, "True", "x", Null
    Tries c, "FontWeight", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Shut
    CommandButtonTakes = Logged()
End Function

Public Function TextBoxHas() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.TextBox.1")
    L TypeName(c), c.Name
    Tell c, "AutoSize AutoTab AutoWordSelect BackColor BackStyle BorderColor BorderStyle BordersSuppress CurLine CurTargetX CurTargetY CurX CurY DropButtonStyle EnterKeyBehavior Enabled Font FontBold FontItalic FontName FontSize FontStrikethru FontUnderline FontWeight ForeColor HideSelection IntegralHeight LineCount Locked MaxLength MouseIcon MousePointer MultiLine PasswordChar ScrollBars SelectionMargin SelLength SelStart SelText ShowDropButtonWhen SpecialEffect TabKeyBehavior Text TextAlign TextLength Valid Value WordWrap IMEMode EnterFieldBehavior DragBehavior DisplayStyle"
    Tell c, "Cancel ControlSource ControlTipText Default Height HelpContextID LayoutEffect Left Name Parent RowSource TabIndex TabStop Tag Top Visible Width BoundValue"
    Shut
    TextBoxHas = Logged()
End Function

Public Function TextBoxTakes() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.TextBox.1")
    Tries c, "AutoSize", True, False, 5, "True", "x", Null
    Tries c, "AutoTab", True, False, 5, "True", "x", Null
    Tries c, "AutoWordSelect", True, False, 5, "True", "x", Null
    Tries c, "BackColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "BackStyle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "BorderColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "BorderStyle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "BordersSuppress", True, False, 5, "True", "x", Null
    Tries c, "DropButtonStyle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "EnterKeyBehavior", True, False, 5, "True", "x", Null
    Tries c, "Enabled", True, False, 5, "True", "x", Null
    Tries c, "FontBold", True, False, 5, "True", "x", Null
    Tries c, "FontItalic", True, False, 5, "True", "x", Null
    Tries c, "FontName", "a", "abc", 5, "", Null
    Tries c, "FontSize", 10, 8.3, 0, -1, 1000, "9", "x"
    Tries c, "FontStrikethru", True, False, 5, "True", "x", Null
    Tries c, "FontUnderline", True, False, 5, "True", "x", Null
    Tries c, "FontWeight", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "ForeColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "HideSelection", True, False, 5, "True", "x", Null
    Tries c, "IntegralHeight", True, False, 5, "True", "x", Null
    Tries c, "Locked", True, False, 5, "True", "x", Null
    Tries c, "MaxLength", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "MousePointer", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "MultiLine", True, False, 5, "True", "x", Null
    Tries c, "PasswordChar", "a", "abc", 5, "", Null
    Tries c, "ScrollBars", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "SelectionMargin", True, False, 5, "True", "x", Null
    Tries c, "ShowDropButtonWhen", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "SpecialEffect", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "TabKeyBehavior", True, False, 5, "True", "x", Null
    Tries c, "TextAlign", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "WordWrap", True, False, 5, "True", "x", Null
    Tries c, "IMEMode", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "EnterFieldBehavior", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "DragBehavior", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Shut
    TextBoxTakes = Logged()
End Function

Public Function ListBoxHas() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.ListBox.1")
    L TypeName(c), c.Name
    Tell c, "BackColor BorderColor BorderStyle BordersSuppress BoundColumn ColumnCount ColumnHeads ColumnWidths Enabled Font FontBold FontItalic FontName FontSize FontStrikethru FontUnderline FontWeight ForeColor IntegralHeight ListCount ListIndex ListStyle ListWidth Locked MatchEntry MouseIcon MousePointer MultiSelect SpecialEffect Text TextColumn TopIndex Valid Value IMEMode DisplayStyle TextAlign"
    Tell c, "Cancel ControlSource ControlTipText Default Height HelpContextID LayoutEffect Left Name Parent RowSource TabIndex TabStop Tag Top Visible Width BoundValue"
    Shut
    ListBoxHas = Logged()
End Function

Public Function ListBoxTakes() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.ListBox.1")
    Tries c, "BackColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "BorderColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "BorderStyle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "BordersSuppress", True, False, 5, "True", "x", Null
    Tries c, "BoundColumn", 0, 1, 2, -1, -2, 3, 99, "1", "x", Null
    Tries c, "ColumnCount", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "ColumnHeads", True, False, 5, "True", "x", Null
    Tries c, "ColumnWidths", 5, "", Null
    Tries c, "Enabled", True, False, 5, "True", "x", Null
    Tries c, "FontBold", True, False, 5, "True", "x", Null
    Tries c, "FontItalic", True, False, 5, "True", "x", Null
    Tries c, "FontName", "a", "abc", 5, "", Null
    Tries c, "FontSize", 10, 8.3, 0, -1, 1000, "9", "x"
    Tries c, "FontStrikethru", True, False, 5, "True", "x", Null
    Tries c, "FontUnderline", True, False, 5, "True", "x", Null
    Tries c, "FontWeight", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "ForeColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "IntegralHeight", True, False, 5, "True", "x", Null
    Tries c, "ListStyle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Locked", True, False, 5, "True", "x", Null
    Tries c, "MatchEntry", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "MousePointer", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "MultiSelect", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "SpecialEffect", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "TextColumn", 0, 1, 2, -1, -2, 3, 99, "1", "x", Null
    Tries c, "IMEMode", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "TextAlign", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Shut
    ListBoxTakes = Logged()
End Function

Public Function ComboBoxHas() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.ComboBox.1")
    L TypeName(c), c.Name
    Tell c, "AutoSize AutoTab AutoWordSelect BackColor BackStyle BorderColor BorderStyle BordersSuppress BoundColumn ColumnCount ColumnHeads ColumnWidths CurTargetX CurTargetY CurX DropButtonStyle Enabled Font FontBold FontItalic FontName FontSize FontStrikethru FontUnderline FontWeight ForeColor HideSelection LineCount ListCount ListIndex ListRows ListStyle ListWidth Locked MatchEntry MatchFound MatchRequired MaxLength MouseIcon MousePointer SelectionMargin SelLength SelStart SelText ShowDropButtonWhen SpecialEffect Style Text TextAlign TextColumn TextLength TopIndex Valid Value IMEMode EnterFieldBehavior DragBehavior DisplayStyle"
    Tell c, "Cancel ControlSource ControlTipText Default Height HelpContextID LayoutEffect Left Name Parent RowSource TabIndex TabStop Tag Top Visible Width BoundValue"
    Shut
    ComboBoxHas = Logged()
End Function

Public Function ComboBoxTakes() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.ComboBox.1")
    Tries c, "AutoSize", True, False, 5, "True", "x", Null
    Tries c, "AutoTab", True, False, 5, "True", "x", Null
    Tries c, "AutoWordSelect", True, False, 5, "True", "x", Null
    Tries c, "BackColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "BackStyle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "BorderColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "BorderStyle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "BordersSuppress", True, False, 5, "True", "x", Null
    Tries c, "BoundColumn", 0, 1, 2, -1, -2, 3, 99, "1", "x", Null
    Tries c, "ColumnCount", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "ColumnHeads", True, False, 5, "True", "x", Null
    Tries c, "ColumnWidths", 5, "", Null
    Tries c, "DropButtonStyle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Enabled", True, False, 5, "True", "x", Null
    Tries c, "FontBold", True, False, 5, "True", "x", Null
    Tries c, "FontItalic", True, False, 5, "True", "x", Null
    Tries c, "FontName", "a", "abc", 5, "", Null
    Tries c, "FontSize", 10, 8.3, 0, -1, 1000, "9", "x"
    Tries c, "FontStrikethru", True, False, 5, "True", "x", Null
    Tries c, "FontUnderline", True, False, 5, "True", "x", Null
    Tries c, "FontWeight", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "ForeColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "HideSelection", True, False, 5, "True", "x", Null
    Tries c, "ListRows", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "ListStyle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Locked", True, False, 5, "True", "x", Null
    Tries c, "MatchEntry", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "MatchRequired", True, False, 5, "True", "x", Null
    Tries c, "MaxLength", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "MousePointer", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "SelectionMargin", True, False, 5, "True", "x", Null
    Tries c, "ShowDropButtonWhen", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "SpecialEffect", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Style", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "TextAlign", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "TextColumn", 0, 1, 2, -1, -2, 3, 99, "1", "x", Null
    Tries c, "IMEMode", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "EnterFieldBehavior", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "DragBehavior", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Shut
    ComboBoxTakes = Logged()
End Function

Public Function CheckBoxHas() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.CheckBox.1")
    L TypeName(c), c.Name
    Tell c, "Accelerator Alignment AutoSize BackColor BackStyle BordersSuppress Caption Enabled Font FontBold FontItalic FontName FontSize FontStrikethru FontUnderline FontWeight ForeColor Locked MouseIcon MousePointer MultiSelect Picture PicturePosition SpecialEffect TripleState Valid Value WordWrap DisplayStyle GroupName TextAlign"
    Tell c, "Cancel ControlSource ControlTipText Default Height HelpContextID LayoutEffect Left Name Parent RowSource TabIndex TabStop Tag Top Visible Width BoundValue"
    Shut
    CheckBoxHas = Logged()
End Function

Public Function CheckBoxTakes() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.CheckBox.1")
    Tries c, "Accelerator", "a", "abc", 5, "", Null
    Tries c, "Alignment", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "AutoSize", True, False, 5, "True", "x", Null
    Tries c, "BackColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "BackStyle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "BordersSuppress", True, False, 5, "True", "x", Null
    Tries c, "Caption", "a", "abc", 5, "", Null
    Tries c, "Enabled", True, False, 5, "True", "x", Null
    Tries c, "FontBold", True, False, 5, "True", "x", Null
    Tries c, "FontItalic", True, False, 5, "True", "x", Null
    Tries c, "FontName", "a", "abc", 5, "", Null
    Tries c, "FontSize", 10, 8.3, 0, -1, 1000, "9", "x"
    Tries c, "FontStrikethru", True, False, 5, "True", "x", Null
    Tries c, "FontUnderline", True, False, 5, "True", "x", Null
    Tries c, "FontWeight", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "ForeColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "Locked", True, False, 5, "True", "x", Null
    Tries c, "MousePointer", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "MultiSelect", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "PicturePosition", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "SpecialEffect", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "TripleState", True, False, 5, "True", "x", Null
    Tries c, "WordWrap", True, False, 5, "True", "x", Null
    Tries c, "GroupName", "a", "abc", 5, "", Null
    Tries c, "TextAlign", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Shut
    CheckBoxTakes = Logged()
End Function

Public Function OptionButtonHas() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.OptionButton.1")
    L TypeName(c), c.Name
    Tell c, "Accelerator Alignment AutoSize BackColor BackStyle BordersSuppress Caption Enabled Font FontBold FontItalic FontName FontSize FontStrikethru FontUnderline FontWeight ForeColor Locked MouseIcon MousePointer MultiSelect Picture PicturePosition SpecialEffect TripleState Valid Value WordWrap DisplayStyle GroupName TextAlign"
    Tell c, "Cancel ControlSource ControlTipText Default Height HelpContextID LayoutEffect Left Name Parent RowSource TabIndex TabStop Tag Top Visible Width BoundValue"
    Shut
    OptionButtonHas = Logged()
End Function

Public Function OptionButtonTakes() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.OptionButton.1")
    Tries c, "Accelerator", "a", "abc", 5, "", Null
    Tries c, "Alignment", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "AutoSize", True, False, 5, "True", "x", Null
    Tries c, "BackColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "BackStyle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "BordersSuppress", True, False, 5, "True", "x", Null
    Tries c, "Caption", "a", "abc", 5, "", Null
    Tries c, "Enabled", True, False, 5, "True", "x", Null
    Tries c, "FontBold", True, False, 5, "True", "x", Null
    Tries c, "FontItalic", True, False, 5, "True", "x", Null
    Tries c, "FontName", "a", "abc", 5, "", Null
    Tries c, "FontSize", 10, 8.3, 0, -1, 1000, "9", "x"
    Tries c, "FontStrikethru", True, False, 5, "True", "x", Null
    Tries c, "FontUnderline", True, False, 5, "True", "x", Null
    Tries c, "FontWeight", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "ForeColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "Locked", True, False, 5, "True", "x", Null
    Tries c, "MousePointer", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "MultiSelect", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "PicturePosition", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "SpecialEffect", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "TripleState", True, False, 5, "True", "x", Null
    Tries c, "WordWrap", True, False, 5, "True", "x", Null
    Tries c, "GroupName", "a", "abc", 5, "", Null
    Tries c, "TextAlign", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Shut
    OptionButtonTakes = Logged()
End Function

Public Function ToggleButtonHas() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.ToggleButton.1")
    L TypeName(c), c.Name
    Tell c, "Accelerator Alignment AutoSize BackColor BackStyle BordersSuppress Caption Enabled Font FontBold FontItalic FontName FontSize FontStrikethru FontUnderline FontWeight ForeColor Locked MouseIcon MousePointer MultiSelect Picture PicturePosition SpecialEffect TripleState Valid Value WordWrap DisplayStyle GroupName TextAlign"
    Tell c, "Cancel ControlSource ControlTipText Default Height HelpContextID LayoutEffect Left Name Parent RowSource TabIndex TabStop Tag Top Visible Width BoundValue"
    Shut
    ToggleButtonHas = Logged()
End Function

Public Function ToggleButtonTakes() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.ToggleButton.1")
    Tries c, "Accelerator", "a", "abc", 5, "", Null
    Tries c, "Alignment", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "AutoSize", True, False, 5, "True", "x", Null
    Tries c, "BackColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "BackStyle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "BordersSuppress", True, False, 5, "True", "x", Null
    Tries c, "Caption", "a", "abc", 5, "", Null
    Tries c, "Enabled", True, False, 5, "True", "x", Null
    Tries c, "FontBold", True, False, 5, "True", "x", Null
    Tries c, "FontItalic", True, False, 5, "True", "x", Null
    Tries c, "FontName", "a", "abc", 5, "", Null
    Tries c, "FontSize", 10, 8.3, 0, -1, 1000, "9", "x"
    Tries c, "FontStrikethru", True, False, 5, "True", "x", Null
    Tries c, "FontUnderline", True, False, 5, "True", "x", Null
    Tries c, "FontWeight", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "ForeColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "Locked", True, False, 5, "True", "x", Null
    Tries c, "MousePointer", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "MultiSelect", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "PicturePosition", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "SpecialEffect", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "TripleState", True, False, 5, "True", "x", Null
    Tries c, "WordWrap", True, False, 5, "True", "x", Null
    Tries c, "GroupName", "a", "abc", 5, "", Null
    Tries c, "TextAlign", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Shut
    ToggleButtonTakes = Logged()
End Function

Public Function ScrollBarHas() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.ScrollBar.1")
    L TypeName(c), c.Name
    Tell c, "BackColor ForeColor Enabled MousePointer Value Min Max SmallChange LargeChange ProportionalThumb Orientation Delay MouseIcon"
    Tell c, "Cancel ControlSource ControlTipText Default Height HelpContextID LayoutEffect Left Name Parent RowSource TabIndex TabStop Tag Top Visible Width BoundValue"
    Shut
    ScrollBarHas = Logged()
End Function

Public Function ScrollBarTakes() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.ScrollBar.1")
    Tries c, "BackColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "ForeColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "Enabled", True, False, 5, "True", "x", Null
    Tries c, "MousePointer", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Min", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "Max", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "SmallChange", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "LargeChange", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "ProportionalThumb", True, False, 5, "True", "x", Null
    Tries c, "Orientation", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Delay", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Shut
    ScrollBarTakes = Logged()
End Function

Public Function SpinButtonHas() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.SpinButton.1")
    L TypeName(c), c.Name
    Tell c, "BackColor ForeColor Enabled MousePointer Value Min Max SmallChange Orientation MouseIcon Delay"
    Tell c, "Cancel ControlSource ControlTipText Default Height HelpContextID LayoutEffect Left Name Parent RowSource TabIndex TabStop Tag Top Visible Width BoundValue"
    Shut
    SpinButtonHas = Logged()
End Function

Public Function SpinButtonTakes() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.SpinButton.1")
    Tries c, "BackColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "ForeColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "Enabled", True, False, 5, "True", "x", Null
    Tries c, "MousePointer", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Min", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "Max", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "SmallChange", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "Orientation", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Delay", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Shut
    SpinButtonTakes = Logged()
End Function

Public Function ImageHas() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.Image.1")
    L TypeName(c), c.Name
    Tell c, "Enabled MousePointer AutoSize BackColor BackStyle BorderColor BorderStyle Picture MouseIcon PictureSizeMode PictureAlignment PictureTiling SpecialEffect"
    Tell c, "Cancel ControlSource ControlTipText Default Height HelpContextID LayoutEffect Left Name Parent RowSource TabIndex TabStop Tag Top Visible Width BoundValue"
    Shut
    ImageHas = Logged()
End Function

Public Function ImageTakes() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.Image.1")
    Tries c, "Enabled", True, False, 5, "True", "x", Null
    Tries c, "MousePointer", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "AutoSize", True, False, 5, "True", "x", Null
    Tries c, "BackColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "BackStyle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "BorderColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "BorderStyle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "PictureSizeMode", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "PictureAlignment", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "PictureTiling", True, False, 5, "True", "x", Null
    Tries c, "SpecialEffect", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Shut
    ImageTakes = Logged()
End Function

Public Function FrameHas() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.Frame.1")
    L TypeName(c), c.Name
    Tell c, "ActiveControl BackColor BorderColor BorderStyle CanRedo CanUndo Caption Controls Cycle Enabled Font ForeColor InsideHeight InsideWidth KeepScrollBarsVisible MouseIcon MousePointer PictureAlignment Picture PictureSizeMode PictureTiling ScrollBars ScrollHeight ScrollLeft ScrollTop ScrollWidth Selected SpecialEffect VerticalScrollBarSide Zoom"
    Tell c, "Cancel ControlSource ControlTipText Default Height HelpContextID LayoutEffect Left Name Parent RowSource TabIndex TabStop Tag Top Visible Width BoundValue"
    Shut
    FrameHas = Logged()
End Function

Public Function FrameTakes() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.Frame.1")
    Tries c, "BackColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "BorderColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "BorderStyle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Caption", "a", "abc", 5, "", Null
    Tries c, "Cycle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Enabled", True, False, 5, "True", "x", Null
    Tries c, "ForeColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "KeepScrollBarsVisible", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "MousePointer", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "PictureAlignment", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "PictureSizeMode", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "PictureTiling", True, False, 5, "True", "x", Null
    Tries c, "ScrollBars", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "ScrollHeight", 10, 10.1, 0, -5, 100000, "3", "x"
    Tries c, "ScrollLeft", 10, 10.1, 0, -5, 100000, "3", "x"
    Tries c, "ScrollTop", 10, 10.1, 0, -5, 100000, "3", "x"
    Tries c, "ScrollWidth", 10, 10.1, 0, -5, 100000, "3", "x"
    Tries c, "SpecialEffect", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "VerticalScrollBarSide", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Zoom", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Shut
    FrameTakes = Logged()
End Function

Public Function TabStripHas() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.TabStrip.1")
    L TypeName(c), c.Name
    Tell c, "BackColor ForeColor Font FontName FontBold FontItalic FontUnderline FontStrikethru FontSize Enabled MouseIcon MousePointer MultiRow Style TabOrientation ClientTop ClientLeft ClientWidth ClientHeight Tabs SelectedItem Value TabFixedWidth TabFixedHeight FontWeight"
    Tell c, "Cancel ControlSource ControlTipText Default Height HelpContextID LayoutEffect Left Name Parent RowSource TabIndex TabStop Tag Top Visible Width BoundValue"
    Shut
    TabStripHas = Logged()
End Function

Public Function TabStripTakes() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.TabStrip.1")
    Tries c, "BackColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "ForeColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "FontName", "a", "abc", 5, "", Null
    Tries c, "FontBold", True, False, 5, "True", "x", Null
    Tries c, "FontItalic", True, False, 5, "True", "x", Null
    Tries c, "FontUnderline", True, False, 5, "True", "x", Null
    Tries c, "FontStrikethru", True, False, 5, "True", "x", Null
    Tries c, "FontSize", 10, 8.3, 0, -1, 1000, "9", "x"
    Tries c, "Enabled", True, False, 5, "True", "x", Null
    Tries c, "MousePointer", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "MultiRow", True, False, 5, "True", "x", Null
    Tries c, "Style", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "TabOrientation", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "TabFixedWidth", 10, 10.1, 0, -5, 100000, "3", "x"
    Tries c, "TabFixedHeight", 10, 10.1, 0, -5, 100000, "3", "x"
    Tries c, "FontWeight", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Shut
    TabStripTakes = Logged()
End Function

Public Function MultiPageHas() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.MultiPage.1")
    L TypeName(c), c.Name
    Tell c, "BackColor ForeColor Font FontName FontBold FontItalic FontUnderline FontStrikethru FontSize MultiRow Style TabOrientation Enabled SelectedItem Pages Value TabFixedWidth TabFixedHeight FontWeight"
    Tell c, "Cancel ControlSource ControlTipText Default Height HelpContextID LayoutEffect Left Name Parent RowSource TabIndex TabStop Tag Top Visible Width BoundValue"
    Shut
    MultiPageHas = Logged()
End Function

Public Function MultiPageTakes() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.MultiPage.1")
    Tries c, "BackColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "ForeColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "FontName", "a", "abc", 5, "", Null
    Tries c, "FontBold", True, False, 5, "True", "x", Null
    Tries c, "FontItalic", True, False, 5, "True", "x", Null
    Tries c, "FontUnderline", True, False, 5, "True", "x", Null
    Tries c, "FontStrikethru", True, False, 5, "True", "x", Null
    Tries c, "FontSize", 10, 8.3, 0, -1, 1000, "9", "x"
    Tries c, "MultiRow", True, False, 5, "True", "x", Null
    Tries c, "Style", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "TabOrientation", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Enabled", True, False, 5, "True", "x", Null
    Tries c, "TabFixedWidth", 10, 10.1, 0, -5, 100000, "3", "x"
    Tries c, "TabFixedHeight", 10, 10.1, 0, -5, 100000, "3", "x"
    Tries c, "FontWeight", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Shut
    MultiPageTakes = Logged()
End Function

Public Function DialogHas() As String
    Away
    Load Empty0
    Tell Empty0, "ActiveControl BackColor BorderColor BorderStyle CanRedo CanUndo Caption Controls Cycle Enabled Font ForeColor InsideHeight InsideWidth KeepScrollBarsVisible MouseIcon MousePointer PictureAlignment Picture PictureSizeMode PictureTiling ScrollBars ScrollHeight ScrollLeft ScrollTop ScrollWidth Selected SpecialEffect VerticalScrollBarSide Zoom"
    Tell Empty0, "Name Tag Visible StartUpPosition HelpContextID WhatsThisButton WhatsThisHelp RightToLeft ShowModal Parent Left TabIndex"
    Shut
    DialogHas = Logged()
End Function

Public Function DialogTakes() As String
    Dim c As Object
    Away
    Set c = Empty0
    Tries c, "BackColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "BorderColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "BorderStyle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Caption", "a", "abc", 5, "", Null
    Tries c, "Cycle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Enabled", True, False, 5, "True", "x", Null
    Tries c, "ForeColor", 255, &H80000005, -1, &H1000000, &H80000099, "7", "x"
    Tries c, "KeepScrollBarsVisible", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "MousePointer", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "PictureAlignment", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "PictureSizeMode", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "PictureTiling", True, False, 5, "True", "x", Null
    Tries c, "ScrollBars", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "ScrollHeight", 10, 10.1, 0, -5, 100000, "3", "x"
    Tries c, "ScrollLeft", 10, 10.1, 0, -5, 100000, "3", "x"
    Tries c, "ScrollTop", 10, 10.1, 0, -5, 100000, "3", "x"
    Tries c, "ScrollWidth", 10, 10.1, 0, -5, 100000, "3", "x"
    Tries c, "SpecialEffect", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "VerticalScrollBarSide", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Zoom", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "StartUpPosition", 0, 1, 2, 3, 4, -1
    Tries c, "Tag", "a", 5, Null
    Tries c, "Visible", True, False
    Tries c, "Name", "Other"
    Tries c, "Width", 100, 10, -5, 5000
    Shut
    DialogTakes = Logged()
End Function

Public Function PageHas() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.MultiPage.1")
    c.Pages(0).Caption = "First": c.Pages(0).Name = "PageOne"
    Tell c.Pages(0), "Controls Selected ActiveControl CanRedo CanUndo Cycle Caption ControlTipText Enabled Index InsideHeight InsideWidth KeepScrollBarsVisible Name PictureAlignment Picture PictureSizeMode PictureTiling ScrollBars ScrollHeight ScrollLeft ScrollTop ScrollWidth Tag TransitionEffect TransitionPeriod VerticalScrollBarSide Visible Zoom Accelerator Parent"
    Set c = Empty0.Controls.Add("Forms.TabStrip.1")
    c.Tabs(0).Caption = "First": c.Tabs(0).Name = "TabOne"
    Tell c.Tabs(0), "Caption ControlTipText Enabled Index Name Tag Visible Accelerator"
    Shut
    PageHas = Logged()
End Function

Public Function PageTakes() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.MultiPage.1").Pages(1)
    Tries c, "Cycle", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Caption", "a", "abc", 5, "", Null
    Tries c, "ControlTipText", "a", "abc", 5, "", Null
    Tries c, "Enabled", True, False, 5, "True", "x", Null
    Tries c, "KeepScrollBarsVisible", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Name", "a", "abc", 5, "", Null
    Tries c, "PictureAlignment", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "PictureSizeMode", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "PictureTiling", True, False, 5, "True", "x", Null
    Tries c, "ScrollBars", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "ScrollHeight", 10, 10.1, 0, -5, 100000, "3", "x"
    Tries c, "ScrollLeft", 10, 10.1, 0, -5, 100000, "3", "x"
    Tries c, "ScrollTop", 10, 10.1, 0, -5, 100000, "3", "x"
    Tries c, "ScrollWidth", 10, 10.1, 0, -5, 100000, "3", "x"
    Tries c, "Tag", "a", "abc", 5, "", Null
    Tries c, "TransitionEffect", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "TransitionPeriod", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "VerticalScrollBarSide", 0, 1, 2, 3, 4, 5, 6, 7, 13, 99, -1, "1", "x", Null
    Tries c, "Visible", True, False, 5, "True", "x", Null
    Tries c, "Zoom", 0, 5, -1, 70000, 2.5, "7", "x", 3000000000#
    Tries c, "Accelerator", "a", "abc", 5, Null
    Set c = Empty0.Controls.Add("Forms.TabStrip.1").Tabs(1)
    Tries c, "Caption", "a", "abc", 5, "", Null
    Tries c, "ControlTipText", "a", "abc", 5, "", Null
    Tries c, "Enabled", True, False, 5, "True", "x", Null
    Tries c, "Name", "a", "abc", 5, "", Null
    Tries c, "Tag", "a", "abc", 5, "", Null
    Tries c, "Visible", True, False, 5, "True", "x", Null
    Tries c, "Accelerator", "a", "abc", 5, Null
    Shut
    PageTakes = Logged()
End Function

Public Function ContainedTakes() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.TextBox.1")
    Tries c, "Left", 10, 10.1, 0, -5, 5000, 100000, "3", "x"
    Tries c, "Top", 10, 10.1, 0, -5, 33.33
    Tries c, "Width", 10, 10.1, 0, -5, 5000, 100000
    Tries c, "Height", 10, 10.1, 0, -5, 5000
    Tries c, "Name", "Other", "TextBox1", "2x", "", "a b", 5
    Tries c, "TabIndex", 0, 5, -1, 99
    Tries c, "TabStop", False, True, "x"
    Tries c, "Tag", "a", 5, "", Null
    Tries c, "Visible", False, True, 5
    Tries c, "ControlTipText", "a", 5, ""
    Tries c, "HelpContextID", 5, -1
    Tries c, "ControlSource", "Sheet1!A1", "nowhere!A1", "", "x y", "A1"
    Tries c, "Default", True
    Tries c, "Cancel", True
    Set c = Empty0.Controls.Add("Forms.CommandButton.1")
    Tries c, "Default", True, False
    Tries c, "Cancel", True, False
    Shut
    ContainedTakes = Logged()
End Function

Public Function ValuesTaken() As String
    Dim c As Object
    Away
    Set c = Empty0.Controls.Add("Forms.CheckBox.1")
    Tries c, "Value", True, False, Null, 1, 0, 5, "True", "x", "", Empty
    c.TripleState = True
    Tries c, "Value", True, False, Null, 1, 2, "", "Wahr", "0"
    Set c = Empty0.Controls.Add("Forms.OptionButton.1")
    Tries c, "Value", True, False, Null, 1, 0, "x"
    Set c = Empty0.Controls.Add("Forms.ToggleButton.1")
    Tries c, "Value", True, False, Null, 1, 0, "x"
    Set c = Empty0.Controls.Add("Forms.TextBox.1")
    Tries c, "Value", "a", 5, 2.5, Null, "", Empty
    Tries c, "Text", "a", 5, 2.5, Null, ""
    Tries c, "SelStart", 0, 3, -1
    c.Text = "hello"
    Tries c, "SelStart", 0, 3, 5, 6, -1, "x"
    Tries c, "SelLength", 0, 3, 6, -1
    c.SelStart = 1: c.SelLength = 2
    On Error Resume Next
    L c.SelText, c.SelStart, c.SelLength, c.TextLength
    L c.LineCount: Er "lines": L c.CurLine: Er "line": L c.CurX: Er "x": L c.CurTargetX: Er "target"
    c.SelText = "XYZ": L c.Text, c.SelStart, c.SelLength
    Set c = Empty0.Controls.Add("Forms.ScrollBar.1")
    c.Max = 100
    Tries c, "Value", 5, 0, 100, 101, -1, 2.5, "7", "x", Null
    c.Value = 50
    c.Max = 20: L "max 20", c.Value
    c.Min = 30: L "min 30", c.Value, c.Min, c.Max
    Tries c, "Value", 20, 25, 30, 31, 19
    Set c = Empty0.Controls.Add("Forms.SpinButton.1")
    Tries c, "Value", 5, 0, 100, 101, -1, 2.5, "7"
    Set c = Empty0.Controls.Add("Forms.MultiPage.1")
    Tries c, "Value", 1, 0, 2, -1, "1"
    Set c = Empty0.Controls.Add("Forms.TabStrip.1")
    Tries c, "Value", 1, 0, 2, -1, "1"
    Set c = Empty0.Controls.Add("Forms.CommandButton.1")
    Tries c, "Value", True, False, 0
    Set c = Empty0.Controls.Add("Forms.Label.1")
    c = "by itself": L c.Caption, c
    Shut
    ValuesTaken = Logged()
End Function

Public Function Added() As String
    Dim c As Object, n As Variant
    Away
    Load Empty0
    On Error Resume Next
    For Each n In Array("Forms.TextBox.1", "Forms.TextBox", "forms.label.1", "Forms.Nothing.1", "", "TextBox", "Excel.Sheet", "Forms.Page.1", "Forms.UserForm.1", "Forms.Frame.1", "Forms.HTML:Text.1")
        Set c = Nothing
        Set c = Empty0.Controls.Add(n)
        If Err.Number <> 0 Then L n, "error", Err.Number Else L n, TypeName(c), c.Name, c.Left, c.Top, c.Width, c.Height, c.Visible, c.TabIndex
        Err.Clear
    Next
    Set c = Empty0.Controls.Add("Forms.TextBox.1", "Mine", False): Er "named"
    L c.Name, c.Visible, Empty0.Controls.Count, Empty0.Controls("mine").Name
    Set c = Empty0.Controls.Add("Forms.TextBox.1", "Mine"): Er "twice"
    L c.Name
    Set c = Empty0.Controls.Add("Forms.TextBox.1", "a b"): Er "blank"
    L c.Name
    Set c = Empty0.Controls.Add("Forms.TextBox.1", "1a"): Er "digit"
    L c.Name
    L Empty0.Controls("nobody").Name: Er "nobody"
    L Empty0.Controls(99).Name: Er "99"
    L Empty0.Controls(-1).Name: Er "-1"
    L Empty0.Controls(0).Name: Er "0"
    Empty0.Controls.Remove "Mine": Er "remove"
    L Empty0.Controls.Count
    Empty0.Controls.Remove 0: Er "remove 0"
    Empty0.Controls.Remove "nobody": Er "remove nobody"
    Set c = Empty0.Controls.Add("Forms.TextBox.1", "Later")
    L Empty0.Controls!Later.Name, Empty0!Later.Name
    Er "bang"
    Empty0.Controls.Clear: Er "clear"
    L Empty0.Controls.Count
    Shut
    Added = Logged()
End Function

Public Function Fonts() As String
    Dim c As Object, f As Object, g As New StdFont
    Away
    Set c = Empty0.Controls.Add("Forms.Label.1")
    Set f = c.Font
    L TypeName(f), f.Name, f.Size, f.Bold, f.Italic, f.Underline, f.Strikethrough, f.Weight, f.Charset
    f.Size = 12.3: L f.Size, c.Font.Size, c.FontSize
    f.Bold = True: L f.Weight, c.FontBold, c.FontWeight
    c.FontWeight = 300: L f.Bold, f.Weight
    c.FontName = "Arial": L f.Name
    f.Name = "No such font": L f.Name
    g.Name = "Verdana": g.Size = 20
    On Error Resume Next
    Set c.Font = g: Er "set"
    L c.Font.Name, c.Font.Size, c.Font Is g, f.Name
    g.Size = 9
    L c.Font.Size
    c.Font = "Courier New": Er "let": L c.Font.Name
    L f = c.Font: Er "compared"
    Empty0.Controls("Label1").Font.Name = "Arial": Er "by the collection": L c.Font.Name
    Shut
    Fonts = Logged()
End Function
