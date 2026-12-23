' What keys do in dialogs: the way of the Tab key, accelerators, the keys of every control, and their events.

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

'== All form
'= Caption="All" Width=320 Height=174
'+ TextBox T1 6 6 60 18
'+ TextBox T2 6 30 60 18
'+ CheckBox K1 6 54 60 18 Caption="Check" Accelerator="c"
'+ OptionButton O1 6 78 60 18 Caption="One"
'+ OptionButton O2 6 102 60 18 Caption="Two"
'+ ToggleButton G1 6 126 60 18 Caption="Toggle"
'+ ListBox L1 80 6 72 54
'+ ComboBox D1 80 66 72 18
'+ ComboBox D2 80 90 72 18 Style=2
'+ ScrollBar S1 80 114 72 12 Max=100
'+ SpinButton N1 80 132 24 24
'+ CommandButton B1 160 6 60 24 Caption="Button" Accelerator="b"
'+ CommandButton Bd 160 36 60 24 Caption="Default" Default=True
'+ CommandButton Bc 160 66 60 24 Caption="Cancel" Cancel=True
'+ Label Lb 160 96 60 12 Caption="Label" Accelerator="l"
'+ Frame F1 230 6 80 60 Caption="Frame"
'+ MultiPage P1 230 72 80 60
'+ TextBox Fi in F1 6 6 50 18
'+ CommandButton Pi in P1.Page1 6 6 50 18 Caption="In page"
'+ TextBox Pj in P1.Page2 6 6 50 18
'+ TabStrip Y1 230 138 80 30
'+ Image I1 160 114 60 30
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
Private Sub T1_Enter()
    L "T1 Enter"
End Sub
Private Sub T1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "T1 Exit", Cancel, T1.Text
End Sub
Private Sub T1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "T1 BeforeUpdate", Cancel, T1.Text
End Sub
Private Sub T1_AfterUpdate()
    L "T1 AfterUpdate", T1.Text
End Sub
Private Sub T1_Change()
    L "T1 Change", T1.Text
End Sub
Private Sub T1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "T1 DblClick", Cancel
End Sub
Private Sub T1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "T1 MouseDown", Button, Shift, X, Y
End Sub
Private Sub T1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "T1 MouseUp", Button, Shift, X, Y
End Sub
Private Sub T1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "T1 KeyDown", KeyCode, Shift
End Sub
Private Sub T1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "T1 KeyPress", KeyAscii
End Sub
Private Sub T1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "T1 KeyUp", KeyCode, Shift
End Sub
Private Sub T2_Enter()
    L "T2 Enter"
End Sub
Private Sub T2_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "T2 Exit", Cancel, T2.Text
End Sub
Private Sub T2_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "T2 BeforeUpdate", Cancel, T2.Text
End Sub
Private Sub T2_AfterUpdate()
    L "T2 AfterUpdate", T2.Text
End Sub
Private Sub T2_Change()
    L "T2 Change", T2.Text
End Sub
Private Sub T2_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "T2 DblClick", Cancel
End Sub
Private Sub T2_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "T2 MouseDown", Button, Shift, X, Y
End Sub
Private Sub T2_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "T2 MouseUp", Button, Shift, X, Y
End Sub
Private Sub T2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "T2 KeyDown", KeyCode, Shift
End Sub
Private Sub T2_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "T2 KeyPress", KeyAscii
End Sub
Private Sub T2_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "T2 KeyUp", KeyCode, Shift
End Sub
Private Sub K1_Enter()
    L "K1 Enter"
End Sub
Private Sub K1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "K1 Exit", Cancel, K1.Value
End Sub
Private Sub K1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "K1 BeforeUpdate", Cancel, K1.Value
End Sub
Private Sub K1_AfterUpdate()
    L "K1 AfterUpdate", K1.Value
End Sub
Private Sub K1_Change()
    L "K1 Change", K1.Value
End Sub
Private Sub K1_Click()
    L "K1 Click", K1.Value
End Sub
Private Sub K1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "K1 DblClick", Cancel
End Sub
Private Sub K1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "K1 MouseDown", Button, Shift, X, Y
End Sub
Private Sub K1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "K1 MouseUp", Button, Shift, X, Y
End Sub
Private Sub K1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "K1 KeyDown", KeyCode, Shift
End Sub
Private Sub K1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "K1 KeyPress", KeyAscii
End Sub
Private Sub K1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "K1 KeyUp", KeyCode, Shift
End Sub
Private Sub O1_Enter()
    L "O1 Enter"
End Sub
Private Sub O1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "O1 Exit", Cancel, O1.Value
End Sub
Private Sub O1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "O1 BeforeUpdate", Cancel, O1.Value
End Sub
Private Sub O1_AfterUpdate()
    L "O1 AfterUpdate", O1.Value
End Sub
Private Sub O1_Change()
    L "O1 Change", O1.Value
End Sub
Private Sub O1_Click()
    L "O1 Click", O1.Value
End Sub
Private Sub O1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "O1 DblClick", Cancel
End Sub
Private Sub O1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "O1 MouseDown", Button, Shift, X, Y
End Sub
Private Sub O1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "O1 MouseUp", Button, Shift, X, Y
End Sub
Private Sub O1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "O1 KeyDown", KeyCode, Shift
End Sub
Private Sub O1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "O1 KeyPress", KeyAscii
End Sub
Private Sub O1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "O1 KeyUp", KeyCode, Shift
End Sub
Private Sub O2_Enter()
    L "O2 Enter"
End Sub
Private Sub O2_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "O2 Exit", Cancel, O2.Value
End Sub
Private Sub O2_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "O2 BeforeUpdate", Cancel, O2.Value
End Sub
Private Sub O2_AfterUpdate()
    L "O2 AfterUpdate", O2.Value
End Sub
Private Sub O2_Change()
    L "O2 Change", O2.Value
End Sub
Private Sub O2_Click()
    L "O2 Click", O2.Value
End Sub
Private Sub O2_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "O2 DblClick", Cancel
End Sub
Private Sub O2_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "O2 MouseDown", Button, Shift, X, Y
End Sub
Private Sub O2_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "O2 MouseUp", Button, Shift, X, Y
End Sub
Private Sub O2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "O2 KeyDown", KeyCode, Shift
End Sub
Private Sub O2_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "O2 KeyPress", KeyAscii
End Sub
Private Sub O2_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "O2 KeyUp", KeyCode, Shift
End Sub
Private Sub G1_Enter()
    L "G1 Enter"
End Sub
Private Sub G1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "G1 Exit", Cancel, G1.Value
End Sub
Private Sub G1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "G1 BeforeUpdate", Cancel, G1.Value
End Sub
Private Sub G1_AfterUpdate()
    L "G1 AfterUpdate", G1.Value
End Sub
Private Sub G1_Change()
    L "G1 Change", G1.Value
End Sub
Private Sub G1_Click()
    L "G1 Click", G1.Value
End Sub
Private Sub G1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "G1 DblClick", Cancel
End Sub
Private Sub G1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "G1 MouseDown", Button, Shift, X, Y
End Sub
Private Sub G1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "G1 MouseUp", Button, Shift, X, Y
End Sub
Private Sub G1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "G1 KeyDown", KeyCode, Shift
End Sub
Private Sub G1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "G1 KeyPress", KeyAscii
End Sub
Private Sub G1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "G1 KeyUp", KeyCode, Shift
End Sub
Private Sub L1_Enter()
    L "L1 Enter"
End Sub
Private Sub L1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "L1 Exit", Cancel, L1.ListIndex
End Sub
Private Sub L1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "L1 BeforeUpdate", Cancel, L1.ListIndex
End Sub
Private Sub L1_AfterUpdate()
    L "L1 AfterUpdate", L1.ListIndex
End Sub
Private Sub L1_Change()
    L "L1 Change", L1.ListIndex
End Sub
Private Sub L1_Click()
    L "L1 Click", L1.ListIndex
End Sub
Private Sub L1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "L1 DblClick", Cancel
End Sub
Private Sub L1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "L1 MouseDown", Button, Shift, X, Y
End Sub
Private Sub L1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "L1 MouseUp", Button, Shift, X, Y
End Sub
Private Sub L1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "L1 KeyDown", KeyCode, Shift
End Sub
Private Sub L1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "L1 KeyPress", KeyAscii
End Sub
Private Sub L1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "L1 KeyUp", KeyCode, Shift
End Sub
Private Sub D1_Enter()
    L "D1 Enter"
End Sub
Private Sub D1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "D1 Exit", Cancel, D1.Text
End Sub
Private Sub D1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "D1 BeforeUpdate", Cancel, D1.Text
End Sub
Private Sub D1_AfterUpdate()
    L "D1 AfterUpdate", D1.Text
End Sub
Private Sub D1_Change()
    L "D1 Change", D1.Text
End Sub
Private Sub D1_Click()
    L "D1 Click", D1.Text
End Sub
Private Sub D1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "D1 DblClick", Cancel
End Sub
Private Sub D1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "D1 MouseDown", Button, Shift, X, Y
End Sub
Private Sub D1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "D1 MouseUp", Button, Shift, X, Y
End Sub
Private Sub D1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "D1 KeyDown", KeyCode, Shift
End Sub
Private Sub D1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "D1 KeyPress", KeyAscii
End Sub
Private Sub D1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "D1 KeyUp", KeyCode, Shift
End Sub
Private Sub D1_DropButtonClick()
    L "D1 DropButtonClick"
End Sub
Private Sub D2_Enter()
    L "D2 Enter"
End Sub
Private Sub D2_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "D2 Exit", Cancel, D2.Text
End Sub
Private Sub D2_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "D2 BeforeUpdate", Cancel, D2.Text
End Sub
Private Sub D2_AfterUpdate()
    L "D2 AfterUpdate", D2.Text
End Sub
Private Sub D2_Change()
    L "D2 Change", D2.Text
End Sub
Private Sub D2_Click()
    L "D2 Click", D2.Text
End Sub
Private Sub D2_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "D2 DblClick", Cancel
End Sub
Private Sub D2_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "D2 MouseDown", Button, Shift, X, Y
End Sub
Private Sub D2_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "D2 MouseUp", Button, Shift, X, Y
End Sub
Private Sub D2_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "D2 KeyDown", KeyCode, Shift
End Sub
Private Sub D2_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "D2 KeyPress", KeyAscii
End Sub
Private Sub D2_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "D2 KeyUp", KeyCode, Shift
End Sub
Private Sub D2_DropButtonClick()
    L "D2 DropButtonClick"
End Sub
Private Sub S1_Enter()
    L "S1 Enter"
End Sub
Private Sub S1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "S1 Exit", Cancel, S1.Value
End Sub
Private Sub S1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "S1 BeforeUpdate", Cancel, S1.Value
End Sub
Private Sub S1_AfterUpdate()
    L "S1 AfterUpdate", S1.Value
End Sub
Private Sub S1_Change()
    L "S1 Change", S1.Value
End Sub
Private Sub S1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "S1 KeyDown", KeyCode, Shift
End Sub
Private Sub S1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "S1 KeyPress", KeyAscii
End Sub
Private Sub S1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "S1 KeyUp", KeyCode, Shift
End Sub
Private Sub S1_Scroll()
    L "S1 Scroll"
End Sub
Private Sub N1_Enter()
    L "N1 Enter"
End Sub
Private Sub N1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "N1 Exit", Cancel, N1.Value
End Sub
Private Sub N1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "N1 BeforeUpdate", Cancel, N1.Value
End Sub
Private Sub N1_AfterUpdate()
    L "N1 AfterUpdate", N1.Value
End Sub
Private Sub N1_Change()
    L "N1 Change", N1.Value
End Sub
Private Sub N1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "N1 KeyDown", KeyCode, Shift
End Sub
Private Sub N1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "N1 KeyPress", KeyAscii
End Sub
Private Sub N1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "N1 KeyUp", KeyCode, Shift
End Sub
Private Sub N1_SpinUp()
    L "N1 SpinUp"
End Sub
Private Sub N1_SpinDown()
    L "N1 SpinDown"
End Sub
Private Sub B1_Enter()
    L "B1 Enter"
End Sub
Private Sub B1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "B1 Exit", Cancel
End Sub
Private Sub B1_Click()
    L "B1 Click"
End Sub
Private Sub B1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "B1 DblClick", Cancel
End Sub
Private Sub B1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "B1 MouseDown", Button, Shift, X, Y
End Sub
Private Sub B1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "B1 MouseUp", Button, Shift, X, Y
End Sub
Private Sub B1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "B1 KeyDown", KeyCode, Shift
End Sub
Private Sub B1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "B1 KeyPress", KeyAscii
End Sub
Private Sub B1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "B1 KeyUp", KeyCode, Shift
End Sub
Private Sub Bd_Enter()
    L "Bd Enter"
End Sub
Private Sub Bd_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "Bd Exit", Cancel
End Sub
Private Sub Bd_Click()
    L "Bd Click"
End Sub
Private Sub Bd_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "Bd DblClick", Cancel
End Sub
Private Sub Bd_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "Bd MouseDown", Button, Shift, X, Y
End Sub
Private Sub Bd_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "Bd MouseUp", Button, Shift, X, Y
End Sub
Private Sub Bd_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Bd KeyDown", KeyCode, Shift
End Sub
Private Sub Bd_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "Bd KeyPress", KeyAscii
End Sub
Private Sub Bd_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Bd KeyUp", KeyCode, Shift
End Sub
Private Sub Bc_Enter()
    L "Bc Enter"
End Sub
Private Sub Bc_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "Bc Exit", Cancel
End Sub
Private Sub Bc_Click()
    L "Bc Click"
End Sub
Private Sub Bc_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "Bc DblClick", Cancel
End Sub
Private Sub Bc_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "Bc MouseDown", Button, Shift, X, Y
End Sub
Private Sub Bc_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "Bc MouseUp", Button, Shift, X, Y
End Sub
Private Sub Bc_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Bc KeyDown", KeyCode, Shift
End Sub
Private Sub Bc_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "Bc KeyPress", KeyAscii
End Sub
Private Sub Bc_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Bc KeyUp", KeyCode, Shift
End Sub
Private Sub Lb_Click()
    L "Lb Click"
End Sub
Private Sub Lb_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "Lb DblClick", Cancel
End Sub
Private Sub Lb_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "Lb MouseDown", Button, Shift, X, Y
End Sub
Private Sub Lb_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "Lb MouseUp", Button, Shift, X, Y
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
Private Sub F1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "F1 MouseDown", Button, Shift, X, Y
End Sub
Private Sub F1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "F1 MouseUp", Button, Shift, X, Y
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
Private Sub P1_Enter()
    L "P1 Enter"
End Sub
Private Sub P1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "P1 Exit", Cancel, P1.Value
End Sub
Private Sub P1_Change()
    L "P1 Change", P1.Value
End Sub
Private Sub P1_Click(ByVal Index As Long)
    L "P1 Click", Index, P1.Value
End Sub
Private Sub P1_DblClick(ByVal Index As Long, ByVal Cancel As MSForms.ReturnBoolean)
    L "P1 DblClick", Index, Cancel
End Sub
Private Sub P1_MouseDown(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "P1 MouseDown", Index, Button, Shift, X, Y
End Sub
Private Sub P1_MouseUp(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "P1 MouseUp", Index, Button, Shift, X, Y
End Sub
Private Sub P1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "P1 KeyDown", KeyCode, Shift
End Sub
Private Sub P1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "P1 KeyPress", KeyAscii
End Sub
Private Sub P1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "P1 KeyUp", KeyCode, Shift
End Sub
Private Sub P1_AddControl(ByVal Index As Long, ByVal Control As MSForms.Control)
    L "P1 AddControl", Index, Control.Name
End Sub
Private Sub P1_Layout(ByVal Index As Long)
    L "P1 Layout", Index
End Sub
Private Sub Y1_Enter()
    L "Y1 Enter"
End Sub
Private Sub Y1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "Y1 Exit", Cancel, Y1.Value
End Sub
Private Sub Y1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "Y1 BeforeUpdate", Cancel, Y1.Value
End Sub
Private Sub Y1_AfterUpdate()
    L "Y1 AfterUpdate", Y1.Value
End Sub
Private Sub Y1_Change()
    L "Y1 Change", Y1.Value
End Sub
Private Sub Y1_Click(ByVal Index As Long)
    L "Y1 Click", Index, Y1.Value
End Sub
Private Sub Y1_DblClick(ByVal Index As Long, ByVal Cancel As MSForms.ReturnBoolean)
    L "Y1 DblClick", Index, Cancel
End Sub
Private Sub Y1_MouseDown(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "Y1 MouseDown", Index, Button, Shift, X, Y
End Sub
Private Sub Y1_MouseUp(ByVal Index As Long, ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "Y1 MouseUp", Index, Button, Shift, X, Y
End Sub
Private Sub Y1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Y1 KeyDown", KeyCode, Shift
End Sub
Private Sub Y1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "Y1 KeyPress", KeyAscii
End Sub
Private Sub Y1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Y1 KeyUp", KeyCode, Shift
End Sub
Private Sub I1_Click()
    L "I1 Click"
End Sub
Private Sub I1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "I1 DblClick", Cancel
End Sub
Private Sub I1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "I1 MouseDown", Button, Shift, X, Y
End Sub
Private Sub I1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "I1 MouseUp", Button, Shift, X, Y
End Sub
Private Sub Fi_Enter()
    L "Fi Enter"
End Sub
Private Sub Fi_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "Fi Exit", Cancel, Fi.Text
End Sub
Private Sub Fi_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "Fi BeforeUpdate", Cancel, Fi.Text
End Sub
Private Sub Fi_AfterUpdate()
    L "Fi AfterUpdate", Fi.Text
End Sub
Private Sub Fi_Change()
    L "Fi Change", Fi.Text
End Sub
Private Sub Fi_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "Fi DblClick", Cancel
End Sub
Private Sub Fi_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "Fi MouseDown", Button, Shift, X, Y
End Sub
Private Sub Fi_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "Fi MouseUp", Button, Shift, X, Y
End Sub
Private Sub Fi_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Fi KeyDown", KeyCode, Shift
End Sub
Private Sub Fi_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "Fi KeyPress", KeyAscii
End Sub
Private Sub Fi_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Fi KeyUp", KeyCode, Shift
End Sub
Private Sub Pi_Enter()
    L "Pi Enter"
End Sub
Private Sub Pi_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "Pi Exit", Cancel
End Sub
Private Sub Pi_Click()
    L "Pi Click"
End Sub
Private Sub Pi_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "Pi DblClick", Cancel
End Sub
Private Sub Pi_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "Pi MouseDown", Button, Shift, X, Y
End Sub
Private Sub Pi_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "Pi MouseUp", Button, Shift, X, Y
End Sub
Private Sub Pi_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Pi KeyDown", KeyCode, Shift
End Sub
Private Sub Pi_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "Pi KeyPress", KeyAscii
End Sub
Private Sub Pi_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Pi KeyUp", KeyCode, Shift
End Sub
Private Sub Pj_Enter()
    L "Pj Enter"
End Sub
Private Sub Pj_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "Pj Exit", Cancel, Pj.Text
End Sub
Private Sub Pj_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "Pj BeforeUpdate", Cancel, Pj.Text
End Sub
Private Sub Pj_AfterUpdate()
    L "Pj AfterUpdate", Pj.Text
End Sub
Private Sub Pj_Change()
    L "Pj Change", Pj.Text
End Sub
Private Sub Pj_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "Pj DblClick", Cancel
End Sub
Private Sub Pj_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "Pj MouseDown", Button, Shift, X, Y
End Sub
Private Sub Pj_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "Pj MouseUp", Button, Shift, X, Y
End Sub
Private Sub Pj_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Pj KeyDown", KeyCode, Shift
End Sub
Private Sub Pj_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "Pj KeyPress", KeyAscii
End Sub
Private Sub Pj_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Pj KeyUp", KeyCode, Shift
End Sub

'== Questions
Option Explicit

Private Sub Begin()
    Away
    With All
        .L1.List = Array("a", "b", "c", "d", "e")
        .D1.List = Array("one", "two", "three")
        .D2.List = Array("one", "two", "three")
    End With
End Sub

Private Sub Start()
    Begin
    All.Show vbModeless
    DoEvents
    L Logged() & "---"
End Sub

Private Sub Press(what As String)
    L "> " & what
    Hands.Keys what
End Sub

Private Function A() As String
    On Error Resume Next
    A = All.ActiveControl.Name
    If All.ActiveControl.Name = "F1" Then A = A & "." & All.F1.ActiveControl.Name
    If All.ActiveControl.Name = "P1" Then A = A & "." & All.P1.Pages(All.P1.Value).ActiveControl.Name
End Function

Public Function Tabbing() As String
    Dim i As Long, s As String
    Start
    For i = 1 To 24
        Hands.Keys "Tab"
        s = s & " " & A()
    Next
    s = s & " | "
    For i = 1 To 24
        Hands.Keys "+Tab"
        s = s & " " & A()
    Next
    Away
    L s
    Tabbing = Logged()
End Function

Public Function TextKeys() As String
    Start
    Press "x"
    Press "Tab"
    Press "+Tab"
    Press "Enter"
    Press "Esc"
    Press "%c": L A()
    Press "%b": L A()
    Press "%l": L A()
    Press "F5"
    Press "^a"
    Press "Down": L A()
    Press "Left"
    Shut
    TextKeys = Logged()
End Function

Public Function CheckKeys() As String
    Start
    All.K1.SetFocus
    Press "Space"
    Press "Space"
    Press "Enter"
    Press "x"
    Press "Down": L A()
    All.O1.SetFocus
    Press "Space"
    Press "Down": L A()
    Press "Up": L A()
    Press "Tab": L A()
    All.G1.SetFocus
    Press "Space"
    Press "Enter"
    Shut
    CheckKeys = Logged()
End Function

Public Function ListKeys() As String
    Start
    All.L1.SetFocus
    Press "Down"
    Press "Down"
    Press "End"
    Press "Home"
    Press "c"
    Press "PgDn"
    Press "Space"
    Press "Enter"
    Press "Tab"
    L A()
    Press "t"
    Press "h"
    Press "Down"
    Press "Up"
    Press "%Down"
    Press "Down"
    Press "Enter"
    Press "Tab"
    L A()
    Press "o"
    Press "Down"
    Press "F4"
    Press "Down"
    Press "Esc"
    Press "Tab"
    Shut
    ListKeys = Logged()
End Function

Public Function BarKeys() As String
    Start
    All.S1.SetFocus
    Press "Right"
    Press "Down"
    Press "PgDn"
    Press "End"
    Press "Home"
    Press "Left"
    Press "Tab": L A()
    Press "Up"
    Press "Up"
    Press "Down"
    Press "Right"
    Press "Tab": L A()
    Shut
    BarKeys = Logged()
End Function

Public Function ButtonKeys() As String
    Start
    All.B1.SetFocus
    Press "Space"
    Press "Enter"
    Press "Esc"
    Press "x"
    Press "Right": L A()
    All.P1.SetFocus
    Press "Right": L All.P1.Value
    Press "^Tab": L All.P1.Value
    Press "Tab": L A()
    All.Y1.SetFocus
    Press "Right": L All.Y1.Value
    Press "Left": L All.Y1.Value
    Shut
    ButtonKeys = Logged()
End Function
