' Keys in combo boxes, in lists where several rows can be chosen, and in text boxes that behave otherwise.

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

'== Boxes form
'= Caption="Boxes" Width=260 Height=200
'+ ComboBox C1 6 6 80 18
'+ ComboBox C2 6 30 80 18 Style=2
'+ ListBox M1 6 54 80 60 MultiSelect=1
'+ ListBox M2 6 120 80 60 MultiSelect=2
'+ Frame F1 100 6 100 60 Caption="Frame"
'+ TextBox Fa in F1 6 6 60 18
'+ TextBox Fb in F1 6 30 60 18
'+ TextBox Ml 100 72 80 48 MultiLine=True EnterKeyBehavior=True TabKeyBehavior=True
'+ TextBox Mp 100 126 80 48 MultiLine=True
'+ TextBox Au 190 72 50 18 MaxLength=3 AutoTab=True
'+ CommandButton Bn 190 100 50 18 Caption="Go" Default=True
Option Explicit

Private Sub UserForm_Initialize()
    L "UserForm Initialize"
End Sub
Private Sub UserForm_Activate()
    L "UserForm Activate"
End Sub
Private Sub UserForm_Deactivate()
    L "UserForm Deactivate"
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    L "UserForm QueryClose", Cancel, CloseMode
End Sub
Private Sub UserForm_Terminate()
    L "UserForm Terminate"
End Sub
Private Sub UserForm_Resize()
    L "UserForm Resize"
End Sub
Private Sub UserForm_Click()
    L "UserForm Click"
End Sub
Private Sub UserForm_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "UserForm DblClick", Cancel
End Sub
Private Sub UserForm_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "UserForm MouseDown", Button, Shift, X, Y
End Sub
Private Sub UserForm_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "UserForm MouseUp", Button, Shift, X, Y
End Sub
Private Sub UserForm_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "UserForm KeyDown", KeyCode, Shift
End Sub
Private Sub UserForm_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "UserForm KeyPress", KeyAscii
End Sub
Private Sub UserForm_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "UserForm KeyUp", KeyCode, Shift
End Sub
Private Sub UserForm_AddControl(ByVal Control As MSForms.Control)
    L "UserForm AddControl", Control.Name
End Sub
Private Sub UserForm_RemoveControl(ByVal Control As MSForms.Control)
    L "UserForm RemoveControl", Control.Name
End Sub
Private Sub UserForm_Layout()
    L "UserForm Layout"
End Sub
Private Sub UserForm_Scroll(ByVal ActionX As MSForms.fmScrollAction, ByVal ActionY As MSForms.fmScrollAction, ByVal RequestDx As Single, ByVal RequestDy As Single, ByVal ActualDx As MSForms.ReturnSingle, ByVal ActualDy As MSForms.ReturnSingle)
    L "UserForm Scroll", ActionX, ActionY, RequestDx, RequestDy
End Sub
Private Sub UserForm_Zoom(Percent As Integer)
    L "UserForm Zoom", Percent
End Sub
Private Sub C1_Enter()
    L "C1 Enter"
End Sub
Private Sub C1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "C1 Exit", Cancel, C1.Text
End Sub
Private Sub C1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "C1 BeforeUpdate", Cancel, C1.Text
End Sub
Private Sub C1_AfterUpdate()
    L "C1 AfterUpdate", C1.Text
End Sub
Private Sub C1_Change()
    L "C1 Change", C1.Text
End Sub
Private Sub C1_Click()
    L "C1 Click", C1.Text
End Sub
Private Sub C1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "C1 DblClick", Cancel
End Sub
Private Sub C1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "C1 KeyDown", KeyCode, Shift
End Sub
Private Sub C1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "C1 KeyPress", KeyAscii
End Sub
Private Sub C1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "C1 KeyUp", KeyCode, Shift
End Sub
Private Sub C1_DropButtonClick()
    L "C1 DropButtonClick"
End Sub
Private Sub C2_Enter()
    L "C2 Enter"
End Sub
Private Sub C2_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "C2 Exit", Cancel, C2.Text
End Sub
Private Sub C2_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "C2 BeforeUpdate", Cancel, C2.Text
End Sub
Private Sub C2_AfterUpdate()
    L "C2 AfterUpdate", C2.Text
End Sub
Private Sub C2_Change()
    L "C2 Change", C2.Text
End Sub
Private Sub C2_Click()
    L "C2 Click", C2.Text
End Sub
Private Sub C2_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "C2 DblClick", Cancel
End Sub
Private Sub C2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "C2 KeyDown", KeyCode, Shift
End Sub
Private Sub C2_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "C2 KeyPress", KeyAscii
End Sub
Private Sub C2_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "C2 KeyUp", KeyCode, Shift
End Sub
Private Sub C2_DropButtonClick()
    L "C2 DropButtonClick"
End Sub
Private Sub M1_Enter()
    L "M1 Enter"
End Sub
Private Sub M1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "M1 Exit", Cancel, M1.ListIndex
End Sub
Private Sub M1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "M1 BeforeUpdate", Cancel, M1.ListIndex
End Sub
Private Sub M1_AfterUpdate()
    L "M1 AfterUpdate", M1.ListIndex
End Sub
Private Sub M1_Change()
    L "M1 Change", M1.ListIndex
End Sub
Private Sub M1_Click()
    L "M1 Click", M1.ListIndex
End Sub
Private Sub M1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "M1 DblClick", Cancel
End Sub
Private Sub M1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "M1 KeyDown", KeyCode, Shift
End Sub
Private Sub M1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "M1 KeyPress", KeyAscii
End Sub
Private Sub M1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "M1 KeyUp", KeyCode, Shift
End Sub
Private Sub M2_Enter()
    L "M2 Enter"
End Sub
Private Sub M2_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "M2 Exit", Cancel, M2.ListIndex
End Sub
Private Sub M2_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "M2 BeforeUpdate", Cancel, M2.ListIndex
End Sub
Private Sub M2_AfterUpdate()
    L "M2 AfterUpdate", M2.ListIndex
End Sub
Private Sub M2_Change()
    L "M2 Change", M2.ListIndex
End Sub
Private Sub M2_Click()
    L "M2 Click", M2.ListIndex
End Sub
Private Sub M2_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "M2 DblClick", Cancel
End Sub
Private Sub M2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "M2 KeyDown", KeyCode, Shift
End Sub
Private Sub M2_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "M2 KeyPress", KeyAscii
End Sub
Private Sub M2_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "M2 KeyUp", KeyCode, Shift
End Sub
Private Sub F1_Enter()
    L "F1 Enter"
End Sub
Private Sub F1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "F1 Exit", Cancel
End Sub
Private Sub F1_Click()
    L "F1 Click"
End Sub
Private Sub F1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "F1 DblClick", Cancel
End Sub
Private Sub F1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "F1 KeyDown", KeyCode, Shift
End Sub
Private Sub F1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "F1 KeyPress", KeyAscii
End Sub
Private Sub F1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "F1 KeyUp", KeyCode, Shift
End Sub
Private Sub F1_AddControl(ByVal Control As MSForms.Control)
    L "F1 AddControl", Control.Name
End Sub
Private Sub F1_RemoveControl(ByVal Control As MSForms.Control)
    L "F1 RemoveControl", Control.Name
End Sub
Private Sub F1_Layout()
    L "F1 Layout"
End Sub
Private Sub F1_Scroll(ByVal ActionX As MSForms.fmScrollAction, ByVal ActionY As MSForms.fmScrollAction, ByVal RequestDx As Single, ByVal RequestDy As Single, ByVal ActualDx As MSForms.ReturnSingle, ByVal ActualDy As MSForms.ReturnSingle)
    L "F1 Scroll", ActionX, ActionY, RequestDx, RequestDy, ActualDx.Value, ActualDy.Value
End Sub
Private Sub F1_Zoom(Percent As Integer)
    L "F1 Zoom", Percent
End Sub
Private Sub Fa_Enter()
    L "Fa Enter"
End Sub
Private Sub Fa_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "Fa Exit", Cancel, Fa.Text
End Sub
Private Sub Fa_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "Fa BeforeUpdate", Cancel, Fa.Text
End Sub
Private Sub Fa_AfterUpdate()
    L "Fa AfterUpdate", Fa.Text
End Sub
Private Sub Fa_Change()
    L "Fa Change", Fa.Text
End Sub
Private Sub Fa_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "Fa DblClick", Cancel
End Sub
Private Sub Fa_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Fa KeyDown", KeyCode, Shift
End Sub
Private Sub Fa_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "Fa KeyPress", KeyAscii
End Sub
Private Sub Fa_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Fa KeyUp", KeyCode, Shift
End Sub
Private Sub Fb_Enter()
    L "Fb Enter"
End Sub
Private Sub Fb_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "Fb Exit", Cancel, Fb.Text
End Sub
Private Sub Fb_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "Fb BeforeUpdate", Cancel, Fb.Text
End Sub
Private Sub Fb_AfterUpdate()
    L "Fb AfterUpdate", Fb.Text
End Sub
Private Sub Fb_Change()
    L "Fb Change", Fb.Text
End Sub
Private Sub Fb_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "Fb DblClick", Cancel
End Sub
Private Sub Fb_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Fb KeyDown", KeyCode, Shift
End Sub
Private Sub Fb_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "Fb KeyPress", KeyAscii
End Sub
Private Sub Fb_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Fb KeyUp", KeyCode, Shift
End Sub
Private Sub Ml_Enter()
    L "Ml Enter"
End Sub
Private Sub Ml_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "Ml Exit", Cancel, Ml.Text
End Sub
Private Sub Ml_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "Ml BeforeUpdate", Cancel, Ml.Text
End Sub
Private Sub Ml_AfterUpdate()
    L "Ml AfterUpdate", Ml.Text
End Sub
Private Sub Ml_Change()
    L "Ml Change", Ml.Text
End Sub
Private Sub Ml_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "Ml DblClick", Cancel
End Sub
Private Sub Ml_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Ml KeyDown", KeyCode, Shift
End Sub
Private Sub Ml_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "Ml KeyPress", KeyAscii
End Sub
Private Sub Ml_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Ml KeyUp", KeyCode, Shift
End Sub
Private Sub Mp_Enter()
    L "Mp Enter"
End Sub
Private Sub Mp_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "Mp Exit", Cancel, Mp.Text
End Sub
Private Sub Mp_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "Mp BeforeUpdate", Cancel, Mp.Text
End Sub
Private Sub Mp_AfterUpdate()
    L "Mp AfterUpdate", Mp.Text
End Sub
Private Sub Mp_Change()
    L "Mp Change", Mp.Text
End Sub
Private Sub Mp_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "Mp DblClick", Cancel
End Sub
Private Sub Mp_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Mp KeyDown", KeyCode, Shift
End Sub
Private Sub Mp_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "Mp KeyPress", KeyAscii
End Sub
Private Sub Mp_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Mp KeyUp", KeyCode, Shift
End Sub
Private Sub Au_Enter()
    L "Au Enter"
End Sub
Private Sub Au_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "Au Exit", Cancel, Au.Text
End Sub
Private Sub Au_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "Au BeforeUpdate", Cancel, Au.Text
End Sub
Private Sub Au_AfterUpdate()
    L "Au AfterUpdate", Au.Text
End Sub
Private Sub Au_Change()
    L "Au Change", Au.Text
End Sub
Private Sub Au_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "Au DblClick", Cancel
End Sub
Private Sub Au_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Au KeyDown", KeyCode, Shift
End Sub
Private Sub Au_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "Au KeyPress", KeyAscii
End Sub
Private Sub Au_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Au KeyUp", KeyCode, Shift
End Sub
Private Sub Bn_Enter()
    L "Bn Enter"
End Sub
Private Sub Bn_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "Bn Exit", Cancel
End Sub
Private Sub Bn_Click()
    L "Bn Click"
End Sub
Private Sub Bn_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "Bn DblClick", Cancel
End Sub
Private Sub Bn_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Bn KeyDown", KeyCode, Shift
End Sub
Private Sub Bn_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "Bn KeyPress", KeyAscii
End Sub
Private Sub Bn_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Bn KeyUp", KeyCode, Shift
End Sub

'== Questions
Option Explicit

Private Sub Start()
    Away
    With Boxes
        .C1.List = Array("Apple", "Apricot", "Banana", "banjo", "Cherry")
        .C2.List = Array("one", "two", "three", "twenty")
        .M1.List = Array("a1", "a2", "b1", "b2", "c1", "c2")
        .M2.List = Array("a1", "a2", "b1", "b2", "c1", "c2")
        .Show vbModeless
    End With
    DoEvents
    Log.Logged
End Sub

Private Sub K(k As String)
    L "> " & k
    Hands.Keys k
End Sub

Private Function Chosen(b As Object) As String
    Dim i As Long
    For i = 0 To b.ListCount - 1
        Chosen = Chosen & IIf(b.Selected(i), "1", "0")
    Next
    Chosen = Chosen & " " & b.ListIndex
End Function

Public Function ComboKeys() As String
    Start
    With Boxes
        .C1.SetFocus: Log.Logged
        K "Down": L .C1.ListIndex, .C1.Text, .C1.SelStart, .C1.SelLength
        K "Down": L .C1.ListIndex
        K "Up": L .C1.ListIndex
        K "End": L .C1.ListIndex, .C1.SelStart, .C1.SelLength
        K "PgDn": L .C1.ListIndex
        K "PgUp": L .C1.ListIndex
        K "F4"
        K "Down": L .C1.ListIndex, .C1.Text
        K "Enter": L .C1.ListIndex, .C1.Text
        K "F4"
        K "Down": L .C1.ListIndex, .C1.Text
        K "Esc": L .C1.ListIndex, .C1.Text
        K "Tab"
        .C1.SetFocus: .C1.ListIndex = 0
        K "Up": L .ActiveControl.Name
        .C1.SetFocus: .C1.ListIndex = 4
        K "Down": L .ActiveControl.Name
    End With
    Shut
    ComboKeys = Logged()
End Function

Public Function DropListKeys() As String
    Start
    With Boxes
        .C2.SetFocus: Log.Logged
        L "> t": Hands.Types "t": L .C2.ListIndex, .C2.Text, .C2.SelStart, .C2.SelLength
        L "> t": Hands.Types "t": L .C2.ListIndex, .C2.Text
        L "> w": Hands.Types "w": L .C2.ListIndex, .C2.Text
        L "> z": Hands.Types "z": L .C2.ListIndex, .C2.Text
        K "Down": L .C2.ListIndex
        K "Up": L .C2.ListIndex
        K "Home": L .C2.ListIndex
        K "End": L .C2.ListIndex
        K "Del": L .C2.ListIndex, .C2.Text
        K "Back": L .C2.ListIndex, .C2.Text
        K "F4"
        K "Up": L .C2.ListIndex
        K "Tab": L .C2.ListIndex
    End With
    Shut
    DropListKeys = Logged()
End Function

Public Function SeveralKeys() As String
    Start
    With Boxes
        .M1.SetFocus: Log.Logged
        L Chosen(.M1)
        K "Down": L Chosen(.M1)
        K "Space": L Chosen(.M1)
        K "Down": L Chosen(.M1)
        K "Down Space": L Chosen(.M1)
        K "Space": L Chosen(.M1)
        K "End": L Chosen(.M1)
        L "> b": Hands.Types "b": L Chosen(.M1)
        .M2.SetFocus
        L Chosen(.M2)
        K "Down": L Chosen(.M2)
        K "Down": L Chosen(.M2)
        K "Space": L Chosen(.M2)
        K "End": L Chosen(.M2)
        L "> b": Hands.Types "b": L Chosen(.M2)
    End With
    Shut
    SeveralKeys = Logged()
End Function

Private Function Shown(c As Object) As String
    Shown = Replace(Replace(Replace(c.Text, vbCr, "|"), vbLf, "/"), vbTab, "\t") & " " & c.SelStart & " " & Boxes.ActiveControl.Name
End Function

Public Function ComboTyping() As String
    Start
    With Boxes
        .C1.SetFocus: Log.Logged
        L "> a": Hands.Types "a": L Shown(.C1), .C1.SelLength, .C1.ListIndex
        L "> p": Hands.Types "p": L Shown(.C1), .C1.SelLength, .C1.ListIndex
        L "> r": Hands.Types "r": L Shown(.C1), .C1.SelLength, .C1.ListIndex
        L "> q": Hands.Types "q": L Shown(.C1), .C1.SelLength, .C1.ListIndex
        K "Back": L Shown(.C1), .C1.SelLength, .C1.ListIndex
        K "Home": L Shown(.C1), .C1.SelLength, .C1.ListIndex
        K "+End": L Shown(.C1), .C1.SelLength, .C1.ListIndex
        L "> ban": Hands.Types "ban": L Shown(.C1), .C1.SelLength, .C1.ListIndex
        L "> j": Hands.Types "j": L Shown(.C1), .C1.SelLength, .C1.ListIndex
        K "Right": L Shown(.C1), .C1.SelLength, .C1.ListIndex
        K "Back": L Shown(.C1), .C1.SelLength, .C1.ListIndex
        K "Down": L Shown(.C1), .C1.SelLength, .C1.ListIndex
        K "Del": L Shown(.C1), .C1.SelLength, .C1.ListIndex
        K "Tab"
        .C1.SetFocus: L Shown(.C1), .C1.SelLength
        .C1.MatchEntry = 0: .C1.Text = ""
        L "> first letter b": Hands.Types "b": L Shown(.C1), .C1.SelLength, .C1.ListIndex
        L "> b": Hands.Types "b": L Shown(.C1), .C1.SelLength, .C1.ListIndex
        .C1.MatchEntry = 2: .C1.Text = ""
        L "> none b": Hands.Types "b": L Shown(.C1), .C1.SelLength, .C1.ListIndex
        L "> anana": Hands.Types "anana": L Shown(.C1), .C1.SelLength, .C1.ListIndex
    End With
    Shut
    ComboTyping = Logged()
End Function

Public Function Presses() As String
    Start
    With Boxes
        .Ml.SetFocus: Log.Logged
        Hands.Types "ab"
        K "Back"
        K "^b"
        K "^a": L .Ml.SelStart, .Ml.SelLength
        K "Esc"
        K "Space"
        K "F3"
        .Bn.SetFocus
        K "x"
        K "Esc"
        K "Back"
        .M1.SetFocus
        K "Back"
        K "^a": L Chosen(.M1)
        K "+Down": L Chosen(.M1)
        .M2.SetFocus
        K "+Down": L Chosen(.M2)
        K "+Down": L Chosen(.M2)
        K "^Down": L Chosen(.M2)
        K "^Space": L Chosen(.M2)
        K "Up": L Chosen(.M2)
        K "PgDn": L Chosen(.M2)
        K "Home": L Chosen(.M2)
    End With
    Shut
    Presses = Logged()
End Function

Public Function Entering() As String
    Start
    With Boxes
        .Fa.Text = "first": .Fb.Text = "second": .Au.Text = "x": .C1.Text = "own": .Ml.Text = "one" & vbCrLf & "two"
        .Fa.SetFocus: L .Fa.SelStart, .Fa.SelLength
        Hands.Keys "Down": L .Fb.SelStart, .Fb.SelLength
        Hands.Keys "Tab": L .ActiveControl.Name, .Ml.SelStart, .Ml.SelLength
        .C1.SetFocus: L .C1.SelStart, .C1.SelLength
        Hands.Keys "+Tab": L .ActiveControl.Name
        Hands.Keys "Tab": L .ActiveControl.Name, .C1.SelStart, .C1.SelLength
        .Fb.EnterFieldBehavior = 1: .Fb.SelStart = 2: .Fb.SelLength = 1
        .Fa.SetFocus: Hands.Keys "Tab": L .Fb.SelStart, .Fb.SelLength
        .Fa.SetFocus: .Fb.SetFocus: L .Fb.SelStart, .Fb.SelLength
    End With
    Shut
    Entering = Logged()
End Function

Public Function EnteringFirst() As String
    Away
    Boxes.Au.Text = "abc": Boxes.Au.TabIndex = 0: Boxes.Fa.Text = "in the frame": Boxes.C1.List = Array("a", "b"): Boxes.C1.Value = "b"
    Boxes.Show vbModeless
    DoEvents
    L Boxes.ActiveControl.Name, Boxes.Au.SelStart, Boxes.Au.SelLength
    Shut
    EnteringFirst = Logged()
End Function

Public Function Behaviours() As String
    Start
    With Boxes
        .Ml.SetFocus: Log.Logged
        Hands.Types "ab": Hands.Keys "Enter": Hands.Types "c": Hands.Keys "Tab": Hands.Types "d": L Shown(.Ml), .Ml.LineCount, .Ml.CurLine
        Hands.Keys "Up": L Shown(.Ml), .Ml.CurLine
        Hands.Keys "^Tab": L .ActiveControl.Name
        .Mp.SetFocus: Hands.Types "ab": Hands.Keys "Enter": L Shown(.Mp)
        .Mp.SetFocus: Hands.Keys "End ^Enter": Hands.Types "c": L Shown(.Mp)
        Hands.Keys "Tab": L Shown(.Mp)
        Hands.Types "12": L Shown(.Au)
        Hands.Types "3": L Shown(.Au)
        .Fa.SetFocus
        Hands.Types "x": Hands.Keys "Enter": L .ActiveControl.Name
        .Fa.SetFocus: Hands.Keys "Down": L .ActiveControl.Name, .F1.ActiveControl.Name
        Hands.Keys "Down": L .ActiveControl.Name
        .Fb.SetFocus: Hands.Keys "Tab": L .ActiveControl.Name
        Hands.Keys "+Tab": L .ActiveControl.Name, .F1.ActiveControl.Name
        Hands.Keys "+Tab +Tab": L .ActiveControl.Name
    End With
    Shut
    Behaviours = Logged()
End Function
