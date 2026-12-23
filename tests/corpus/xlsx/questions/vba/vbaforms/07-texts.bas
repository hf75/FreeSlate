' Text boxes and combo boxes worked with the keys and the mouse: the place of the cursor, lines, limits, what a list completes.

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

'== Texts form
'= Caption="Texts" Width=250 Height=200
'+ TextBox One 6 6 80 18
'+ TextBox Many 6 30 80 48 MultiLine=True EnterKeyBehavior=True
'+ TextBox Tabs 6 84 80 48 MultiLine=True EnterKeyBehavior=True TabKeyBehavior=True
'+ TextBox Short 6 138 80 18 MaxLength=3 AutoTab=True
'+ TextBox Secret 92 6 80 18 PasswordChar="*"
'+ TextBox Fixed 92 30 80 18 Locked=True Value="locked"
'+ ComboBox Pick 92 54 80 18
'+ TextBox Recall 92 78 80 18 EnterFieldBehavior=1 Value="recalled"
'+ TextBox Plain 92 102 80 48 MultiLine=True
Option Explicit

Private Sub Short_Change()
    L "Short Change", Short.Text
End Sub

Private Sub One_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii = Asc("x") Then KeyAscii = 0
    If KeyAscii = Asc("y") Then KeyAscii = Asc("Z")
End Sub

Private Sub One_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyF2 Then One.Text = "F2": KeyCode = 0
    If KeyCode = vbKeyDelete Then KeyCode = 0
End Sub

'== Questions
Option Explicit

Private Sub Start()
    Away
    Texts.Show vbModeless
    DoEvents
End Sub

Private Sub T(c As Object)
    L Replace(Replace(Replace(c.Text, vbCr, "|"), vbLf, "/"), vbTab, "\t"), c.SelStart, c.SelLength, Texts.ActiveControl.Name
End Sub

Public Function Typing() As String
    Start
    With Texts
        Hands.Types "Hello world": T .One
        Hands.Keys "Left Left": T .One
        Hands.Keys "^Left": T .One
        Hands.Keys "^Left": T .One
        Hands.Keys "^Right": T .One
        Hands.Keys "Home": T .One
        Hands.Keys "+Right +Right": T .One
        Hands.Types "J": T .One
        Hands.Keys "End": T .One
        Hands.Keys "+Home": T .One
        Hands.Keys "Right": T .One
        Hands.Keys "Back": T .One
        Hands.Keys "^Back": T .One
        Hands.Keys "Home Del": T .One
        Hands.Types "xyz": T .One
        Hands.Keys "F2": T .One
        Hands.Keys "+Left": T .One
        Hands.Keys "Left": T .One
        Hands.Keys "+End": T .One
        Hands.Keys "+^Left": T .One
        Hands.Keys "Up": T .One
    End With
    Shut
    Typing = Logged()
End Function

Public Function Lines() As String
    Start
    With Texts
        .Many.SetFocus
        Hands.Types "ab": Hands.Keys "Enter": Hands.Types "cde": Hands.Keys "Enter": Hands.Types "f": T .Many
        L .Many.LineCount, .Many.CurLine, .Many.TextLength
        Hands.Keys "Up": T .Many
        Hands.Keys "Up": T .Many
        Hands.Keys "End": T .Many
        Hands.Keys "Down": T .Many
        Hands.Keys "+Down": T .Many
        Hands.Keys "^Home": T .Many
        Hands.Keys "^End": T .Many
        Hands.Keys "+Up": T .Many
        Hands.Keys "Back": T .Many
        Hands.Keys "Home Back": T .Many
        .Many.Text = "one two three four five six seven eight": L .Many.LineCount
        Hands.Keys "^Home Down": T .Many
        Hands.Keys "End": T .Many
        Hands.Keys "Home": T .Many
        .Tabs.SetFocus
        Hands.Types "a": Hands.Keys "Tab": Hands.Types "b": T .Tabs
        Hands.Keys "^Tab": L .ActiveControl.Name
        .Plain.SetFocus
        Hands.Types "a": Hands.Keys "Enter": Hands.Types "b": T .Plain
        .Plain.SetFocus
        Hands.Keys "^Enter": Hands.Types "c": T .Plain
        .Plain.SetFocus
        Hands.Keys "+Enter": Hands.Types "d": T .Plain
    End With
    Shut
    Lines = Logged()
End Function

Public Function Limits() As String
    Start
    With Texts
        .Short.SetFocus
        Hands.Types "abc": T .Short
        .Short.SetFocus: L .Short.SelStart, .Short.SelLength
        Hands.Types "d": T .Short
        On Error Resume Next
        .Short.Text = "longer": Er "longer": T .Short
        .Short.MaxLength = 2: Er "shorter": T .Short
        .Secret.SetFocus
        Hands.Types "abc": T .Secret
        .Fixed.SetFocus: L .Fixed.SelStart, .Fixed.SelLength
        Hands.Types "x": T .Fixed
        Hands.Keys "Del": T .Fixed
        .Recall.SetFocus: L .Recall.SelStart, .Recall.SelLength
        Hands.Keys "Tab +Tab": L .Recall.SelStart, .Recall.SelLength
        .One.Text = "entered": .One.SetFocus: L .One.SelStart, .One.SelLength
        Hands.Keys "End Tab +Tab": L .One.SelStart, .One.SelLength
    End With
    Shut
    Limits = Logged()
End Function

Public Function Picking() As String
    Start
    With Texts
        .Pick.List = Array("Apple", "Apricot", "Banana", "banjo", "Cherry")
        .Pick.SetFocus
        On Error Resume Next
        Hands.Types "a": T .Pick: L .Pick.ListIndex
        Hands.Types "p": T .Pick: L .Pick.ListIndex
        Hands.Types "r": T .Pick: L .Pick.ListIndex
        Hands.Types "q": T .Pick: L .Pick.ListIndex
        Hands.Keys "Back": T .Pick: L .Pick.ListIndex
        Hands.Keys "+Home": Hands.Types "ban": T .Pick: L .Pick.ListIndex
        Hands.Types "j": T .Pick: L .Pick.ListIndex
        Hands.Keys "Down": T .Pick: L .Pick.ListIndex
        Hands.Keys "Up Up": T .Pick: L .Pick.ListIndex
        Hands.Keys "+Home Del": T .Pick: L .Pick.ListIndex
        .Pick.MatchEntry = 0
        Hands.Types "b": T .Pick: L .Pick.ListIndex
        Hands.Types "b": T .Pick: L .Pick.ListIndex
        .Pick.MatchEntry = 2: .Pick.Text = "": Er "no text"
        Hands.Types "b": T .Pick: L .Pick.ListIndex
    End With
    Shut
    Picking = Logged()
End Function

Public Function ByMouse() As String
    Start
    With Texts
        .One.Text = "Hello big world"
        Hands.Click "Texts", 15, 15: T .One
        Hands.Click "Texts", 80, 15: T .One
        Hands.Twice "Texts", 25, 15: T .One
        Hands.Down "Texts", 15, 15: Hands.Move "Texts", 45, 15, 1: Hands.Up "Texts", 45, 15: T .One
        Hands.Click "Texts", 15, 15: Hands.Click "Texts", 80, 15, 1, 1: T .One
    End With
    Shut
    ByMouse = Logged()
End Function

Public Function Selected() As String
    Away
    With Texts.One
        .Text = "0123456789"
        L .SelStart, .SelLength, .SelText
        .SelStart = 2: .SelLength = 3: L .SelStart, .SelLength, .SelText
        .SelText = "ab": L .Text, .SelStart, .SelLength
        .SelText = "": L .Text, .SelStart, .SelLength
        .SelStart = 20: L .SelStart
        .SelStart = 0: .SelLength = 99: L .SelLength
        .Text = "new": L .SelStart, .SelLength
        .Value = Null: L .Text, IsNull(.Value)
        .Text = "a" & vbCrLf & "b": L Len(.Text)
    End With
    With Texts.Many
        .Text = "a" & vbCrLf & "b" & vbLf & "c" & vbCr & "d"
        On Error Resume Next
        T Texts.Many: Er "text"
        L .LineCount: Er "lines"
        .SelStart = 2: L .SelStart
        .SelStart = 3: L .SelStart
        .CurLine = 2: Er "line": L .SelStart, .CurLine
        .CurLine = 9: Er "line 9"
    End With
    Shut
    Selected = Logged()
End Function
