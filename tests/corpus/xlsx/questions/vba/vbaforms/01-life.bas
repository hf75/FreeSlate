' Dialogs from Load to Terminate: default instances, others, modal ones, what refuses.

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

'== Ask form
'= Caption="Ask" Width=180 Height=120
'+ TextBox TextBox1 6 6 90 18
'+ CommandButton CommandButton1 6 30 60 24 Caption="OK"
Option Explicit

Public Note As String
Public Refuses As Boolean

Public Function Twice(ByVal x As Double) As Double
    Twice = 2 * x
End Function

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
    If Refuses Then Cancel = True: Refuses = False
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
Private Sub TextBox1_Enter()
    L "TextBox1 Enter"
End Sub
Private Sub TextBox1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "TextBox1 Exit", Cancel, TextBox1.Text
End Sub
Private Sub TextBox1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    L "TextBox1 BeforeUpdate", Cancel, TextBox1.Text
End Sub
Private Sub TextBox1_AfterUpdate()
    L "TextBox1 AfterUpdate", TextBox1.Text
End Sub
Private Sub TextBox1_Change()
    L "TextBox1 Change", TextBox1.Text
End Sub
Private Sub TextBox1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "TextBox1 DblClick", Cancel
End Sub
Private Sub TextBox1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "TextBox1 MouseDown", Button, Shift, X, Y
End Sub
Private Sub TextBox1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "TextBox1 MouseUp", Button, Shift, X, Y
End Sub
Private Sub TextBox1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "TextBox1 KeyDown", KeyCode, Shift
End Sub
Private Sub TextBox1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "TextBox1 KeyPress", KeyAscii
End Sub
Private Sub TextBox1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "TextBox1 KeyUp", KeyCode, Shift
End Sub
Private Sub CommandButton1_Enter()
    L "CommandButton1 Enter"
End Sub
Private Sub CommandButton1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    L "CommandButton1 Exit", Cancel
End Sub
Private Sub CommandButton1_Click()
    L "CommandButton1 Click"
End Sub
Private Sub CommandButton1_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "CommandButton1 DblClick", Cancel
End Sub
Private Sub CommandButton1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "CommandButton1 MouseDown", Button, Shift, X, Y
End Sub
Private Sub CommandButton1_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    L "CommandButton1 MouseUp", Button, Shift, X, Y
End Sub
Private Sub CommandButton1_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "CommandButton1 KeyDown", KeyCode, Shift
End Sub
Private Sub CommandButton1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    L "CommandButton1 KeyPress", KeyAscii
End Sub
Private Sub CommandButton1_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    L "CommandButton1 KeyUp", KeyCode, Shift
End Sub

'== Modal form
'= Caption="Modal" Width=120 Height=60
'+ TextBox TextBox1 6 6 90 18
Option Explicit

Public Way As Long

Private Sub UserForm_Initialize()
    L "Modal Initialize"
End Sub

Private Sub UserForm_Activate()
    L "Modal Activate", Way
    On Error Resume Next
    Select Case Way
        Case 1: Me.Hide
        Case 2: Unload Me
        Case 3
            Me.Show
            Er "show again"
            Ask.Show vbModeless
            Er "show another modeless"
            Me.Hide
        Case 4
            Way = 1
            Dim other As New Modal
            other.Way = 2
            other.Show
            L "other is over", UserForms.Count
            Me.Hide
        Case 5
            TextBox1 = "given"
            Me.Hide
            L "still in Activate", Me.Visible
    End Select
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    L "Modal QueryClose", Cancel, CloseMode
End Sub

Private Sub UserForm_Terminate()
    L "Modal Terminate"
End Sub

'== Begins form
'= Caption="Begins" Width=120 Height=60
Option Explicit

Public Way As Long

Private Sub UserForm_Initialize()
    L "Begins Initialize"
    Unload Me
    L "unloaded itself"
End Sub

Private Sub UserForm_Terminate()
    L "Begins Terminate"
End Sub

'== Questions
Option Explicit

Public Function Loaded() As String
    Away
    L "none", UserForms.Count
    Load Ask
    L "loaded", UserForms.Count, Ask.Visible, Ask.Name, Ask.Caption, UserForms(0).Name, UserForms(0).Caption
    L TypeName(Ask), TypeName(UserForms), TypeName(UserForms(0)), TypeName(Ask.TextBox1), TypeName(Ask.Controls)
    L TypeOf Ask Is Ask, TypeOf Ask Is Object, Ask Is UserForms(0), Ask.TextBox1 Is Ask.Controls("TextBox1")
    Load Ask
    L "again", UserForms.Count
    Unload Ask
    L "unloaded", UserForms.Count
    L "touched [" & Ask.TextBox1.Text & "]", UserForms.Count
    Unload Ask
    Loaded = Logged()
End Function

Public Function Kept() As String
    Away
    Ask.Note = "kept"
    Ask.TextBox1 = "text"
    Ask.Show vbModeless
    L "shown", Ask.Visible
    Ask.Hide
    L "hidden", Ask.Visible, Ask.Note, Ask.TextBox1
    Ask.Show vbModeless
    L "shown again", Ask.Visible
    Unload Ask
    L "[" & Ask.Note & "] [" & Ask.TextBox1 & "]"
    Unload Ask
    Kept = Logged()
End Function

Public Function Instances() As String
    Dim a As Ask, b As Ask, f As Object
    Away
    Set a = New Ask
    Set b = New Ask
    a.Caption = "A": b.Caption = "B": a.Note = "a": b.Note = "b"
    L UserForms.Count, a.Caption, b.Caption, a.Note, b.Note, a Is b, a.Twice(2.5)
    For Each f In UserForms
        L "one", f.Caption
    Next
    Unload a
    L "a unloaded", UserForms.Count
    Set a = Nothing
    L "a gone"
    Set b = Nothing
    L "b gone", UserForms.Count
    Instances = Logged()
End Function

Public Function Unloaded() As String
    Dim a As Ask, s As String
    Away
    Set a = New Ask
    a.Note = "a"
    Unload a
    On Error Resume Next
    s = a.Note: Er "variable": L s
    s = "": s = a.Caption: Er "caption": L s
    s = "": s = a.TextBox1.Text: Er "control": L s
    s = "": s = a.Twice(2): Er "function": L s
    L "count", UserForms.Count
    a.Show vbModeless: Er "show"
    L "count", UserForms.Count
    Unload a: Er "unload again"
    Set a = Nothing
    Unloaded = Logged()
End Function

Public Function Refused() As String
    Away
    Load Ask
    Ask.Refuses = True
    Unload Ask
    L "refused", UserForms.Count
    Unload Ask
    L "gone", UserForms.Count
    Refused = Logged()
End Function

Public Function ByName() As String
    Dim f As Object
    Away
    On Error Resume Next
    Set f = UserForms.Add("Ask"): Er "add"
    L f.Caption, UserForms.Count
    Set f = VBA.UserForms.Add("Nobody"): Er "add nobody"
    Set f = UserForms.Add("Log"): Er "add a module"
    L UserForms(5).Name: Er "too far"
    L UserForms("Ask").Name: Er "by name"
    L UserForms.Item(0).Name: Er "item"
    Shut
    ByName = Logged()
End Function

Public Function Modals() As String
    Away
    Modal.Way = 1
    L "before"
    Modal.Show
    L "after", Modal.Visible, UserForms.Count
    Modal.Show
    L "after again", Modal.Visible
    Unload Modal
    Modal.Way = 2
    Modal.Show
    L "unloaded", UserForms.Count
    Modals = Logged()
End Function

Public Function ModalsInModals() As String
    Away
    Modal.Way = 4
    Modal.Show vbModal
    L "after", UserForms.Count
    Unload Modal
    Modal.Way = 5
    Modal.Show 1
    L "text", Modal.TextBox1
    Unload Modal
    ModalsInModals = Logged()
End Function

Public Function ShownTwice() As String
    Away
    Modal.Way = 3
    Modal.Show
    L "after", UserForms.Count
    Away
    On Error Resume Next
    Ask.Show vbModeless
    Ask.Show vbModeless: Er "modeless again"
    Ask.Show: Er "modal while shown"
    L Ask.Visible
    Unload Ask
    ShownTwice = Logged()
End Function

Public Function UnloadedAtOnce() As String
    Away
    On Error Resume Next
    Begins.Show: Er "show"
    L "count", UserForms.Count
    Load Begins: Er "load"
    L "count", UserForms.Count
    UnloadedAtOnce = Logged()
End Function

Public Function Others() As String
    Dim o As Object
    Away
    On Error Resume Next
    Unload Ask.TextBox1: Er "unload a control"
    Unload Nothing: Er "unload nothing"
    Set o = Sheet1
    Unload o: Er "unload a sheet"
    Load o: Er "load a sheet"
    Set o = Nothing
    Load o: Er "load nothing"
    Shut
    Others = Logged()
End Function

Public Function Places() As String
    Away
    Load Ask
    L "size", Ask.InsideWidth, Ask.InsideHeight, Ask.Width - Ask.InsideWidth, Ask.Height - Ask.InsideHeight
    L "place", Ask.StartUpPosition, Ask.Left, Ask.Top
    Ask.Width = Ask.Width + 30
    L "wider", Ask.InsideWidth, Ask.InsideHeight
    Ask.Move 10, 20
    L "moved", Ask.Left, Ask.Top
    Ask.Move 10, 20, 200, 150
    L "sized", Ask.Left, Ask.Top, Ask.Width, Ask.Height
    Ask.StartUpPosition = 0
    Ask.Left = 33: Ask.Top = 44
    Ask.Show vbModeless
    L "shown", Ask.Left, Ask.Top, Ask.StartUpPosition
    Ask.Height = 90
    L Ask.Height
    Unload Ask
    Places = Logged()
End Function

Public Function Closing() As String
    Away
    Ask.Show vbModeless
    Hands.Keys "%F4"
    L "closed", UserForms.Count
    Ask.Refuses = True
    Ask.Show vbModeless
    Hands.Keys "%F4"
    L "refused", UserForms.Count, Ask.Visible
    Shut
    Closing = Logged()
End Function
