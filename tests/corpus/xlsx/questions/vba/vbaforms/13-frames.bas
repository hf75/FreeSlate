' Frames without a control that can have the keys, and buttons that are neither on nor off.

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

'== Frames form
'= Caption="Frames" Width=260 Height=200
'+ Frame Fe 6 6 60 36 Caption="Empty"
'+ Frame Fl 72 6 60 36 Caption="With a label"
'+ Label In1 in Fl 6 6 40 12 Caption="Only this"
'+ Frame Fo 138 6 60 36 Caption="Off" Enabled=False
'+ TextBox T1 6 48 60 18 Value="one"
'+ Frame Fu 72 48 80 60 Caption="Full"
'+ TextBox T2 in Fu 6 6 60 18 Value="two"
'+ TextBox T3 in Fu 6 28 60 18 Value="three" Enabled=False
'+ Frame Fd 160 48 80 60 Caption="Nothing usable"
'+ TextBox T4 in Fd 6 6 60 18 Value="four" Enabled=False
'+ OptionButton O1 6 112 72 18 Caption="Neither" TripleState=True Value=Null
'+ ToggleButton G1 84 112 72 18 Caption="Neither" TripleState=True Value=Null
'+ CheckBox C1 160 112 72 18 Caption="Neither" TripleState=True Value=Null
'+ OptionButton O2 6 134 72 18 Caption="Off" Value=False
Option Explicit
Private Sub Fe_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "Fe KeyDown", KeyCode.Value, Shift
End Sub

'== Questions
Option Explicit

' Where the focus goes when frames have nothing in them that could have it.
Public Function Walk() As String
    Dim i As Long
    Away
    Frames.Show vbModeless
    DoEvents
    L "first", Frames.ActiveControl.Name
    For i = 1 To 11
        Hands.Keys "Tab"
        L i, Frames.ActiveControl.Name
    Next
    Hands.Keys "+Tab": L "back", Frames.ActiveControl.Name
    Frames.Controls("Fe").SetFocus: L "set", Frames.ActiveControl.Name
    Hands.Keys "Down": L "down", Frames.ActiveControl.Name
    On Error Resume Next
    Frames.Controls("Fo").SetFocus: Er "off": L Frames.ActiveControl.Name
    Frames.Fd.SetFocus: Er "dead": L Frames.ActiveControl.Name
    Shut
    Walk = Logged()
End Function

Public Function Neither() As String
    Away
    With Frames
        L .O1.Value, .G1.Value, .C1.Value, .O2.Value
        L .O1.TripleState, .G1.TripleState
        .O2.Value = True: L .O1.Value, .O2.Value
        .O1.Value = Null: L .O1.Value, .O2.Value
        .G1.Value = Null: L .G1.Value
        .G1.TripleState = False: L .G1.Value
        .G1.Value = Null: L .G1.Value
    End With
    Shut
    Neither = Logged()
End Function
