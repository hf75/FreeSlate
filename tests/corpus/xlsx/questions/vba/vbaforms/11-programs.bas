' Dialogs as programs use them: signing in, entering rows, moving between lists, progress, steps, finding.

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

'== Login form
'= Caption="Sign in" Width=180 Height=110
'+ Label LName 6 8 48 12 Caption="Name" Accelerator="N"
'+ TextBox TName 60 6 100 18
'+ Label LWord 6 32 48 12 Caption="Word" Accelerator="W"
'+ TextBox TWord 60 30 100 18 PasswordChar="*"
'+ CommandButton OkButton 30 60 60 24 Caption="OK" Default=True
'+ CommandButton NoButton 96 60 60 24 Caption="Cancel" Cancel=True
Option Explicit
Public Accepted As Boolean
Public Keys As String

Private Sub UserForm_Activate()
    If Len(Keys) > 0 Then Hands.Types "ann": Hands.Keys "Tab": Hands.Types "open": Hands.Keys Keys
End Sub

Private Sub OkButton_Click()
    If TWord.Text <> "open" Then
        L "wrong", TWord.Text
        TWord.SetFocus
        TWord.SelStart = 0
        TWord.SelLength = Len(TWord.Text)
        Exit Sub
    End If
    Accepted = True
    Me.Hide
End Sub

Private Sub NoButton_Click()
    Me.Hide
End Sub

'== Entry form
'= Caption="Entry" Width=240 Height=170
'+ TextBox Item 60 6 100 18
'+ TextBox Amount 60 30 60 18
'+ ComboBox Unit 60 54 60 18 Style=2
'+ CheckBox Paid 60 78 80 18 Caption="Paid"
'+ CommandButton Add 6 110 60 24 Caption="Add" Accelerator="A"
'+ CommandButton Done 72 110 60 24 Caption="Close" Cancel=True
'+ Label Told 6 140 200 12
Option Explicit

Private Sub UserForm_Initialize()
    Unit.List = Array("kg", "l", "pieces")
    Unit.ListIndex = 0
    Clear
End Sub

Private Sub Clear()
    Item.Text = "": Amount.Text = "": Paid.Value = False
    Item.SetFocus
End Sub

Private Sub Amount_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    Select Case KeyAscii
        Case Asc("0") To Asc("9"), 8
        Case Asc("."): If InStr(Amount.Text, ".") > 0 Then KeyAscii = 0
        Case Else: KeyAscii = 0
    End Select
End Sub

Private Sub Amount_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(Amount.Text) > 0 And Val(Amount.Text) = 0 Then
        Told.Caption = "No amount"
        Cancel = True
    Else
        Told.Caption = ""
    End If
End Sub

Private Sub Item_AfterUpdate()
    Item.Text = UCase$(Left$(Item.Text, 1)) & Mid$(Item.Text, 2)
End Sub

Private Sub Add_Click()
    Dim r As Long
    r = 1
    Do Until Sheet1.Cells(r, 4).Value = "": r = r + 1: Loop
    Sheet1.Cells(r, 1).Value = Item.Text
    Sheet1.Cells(r, 2).Value = Val(Amount.Text)
    Sheet1.Cells(r, 3).Value = Unit.Value
    Sheet1.Cells(r, 4).Value = Paid.Value
    Clear
End Sub

Private Sub Done_Click()
    Unload Me
End Sub

'== Movers form
'= Caption="Move" Width=260 Height=150
'+ ListBox Here 6 6 90 100 MultiSelect=1
'+ ListBox There 140 6 90 100
'+ CommandButton Over 100 20 36 18 Caption=">"
'+ CommandButton Every 100 44 36 18 Caption=">>"
'+ CommandButton Back 100 68 36 18 Caption="<"
Option Explicit

Private Sub UserForm_Initialize()
    Dim n As Variant
    For Each n In Array("Ann", "Bob", "Cid", "Dot", "Eve")
        Here.AddItem n
    Next
End Sub

Private Sub Over_Click()
    Dim i As Long
    For i = Here.ListCount - 1 To 0 Step -1
        If Here.Selected(i) Then
            There.AddItem Here.List(i), 0
            Here.RemoveItem i
        End If
    Next
    Buttons
End Sub

Private Sub Every_Click()
    Dim i As Long
    For i = 0 To Here.ListCount - 1
        There.AddItem Here.List(i)
    Next
    Here.Clear
    Buttons
End Sub

Private Sub Back_Click()
    If There.ListIndex >= 0 Then Here.AddItem There.List(There.ListIndex): There.RemoveItem There.ListIndex
    Buttons
End Sub

Private Sub Buttons()
    Every.Enabled = Here.ListCount > 0
    Back.Enabled = There.ListCount > 0
End Sub

'== Progress form
'= Caption="Working" Width=200 Height=60
'+ Frame Box 6 6 180 24
'+ Label Bar in Box 0 0 0 20 BackColor=&00FF0000
Option Explicit
Public Stopped As Boolean

Public Sub Show_(done As Double)
    Bar.Width = done * (Box.InsideWidth)
    Box.Caption = Format(done, "0%")
    DoEvents
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Cancel = True: Stopped = True
End Sub

'== Steps form
'= Caption="Steps" Width=240 Height=160
'+ MultiPage Pages1 6 6 220 90 Style=2
'+ OptionButton Small in Pages1.Page1 6 6 80 18 Caption="Small"
'+ OptionButton Large in Pages1.Page1 6 30 80 18 Caption="Large"
'+ TextBox Count in Pages1.Page2 6 6 60 18
'+ SpinButton Spin in Pages1.Page2 70 6 12 18
'+ CommandButton Previous 40 104 60 24 Caption="< Back"
'+ CommandButton Following 106 104 60 24 Caption="Next >" Default=True
Option Explicit
Public Result As String

Private Sub UserForm_Initialize()
    Small.Value = True
    Spin.Min = 1: Spin.Max = 5: Spin.Value = 2
    Pages1.Value = 0
    Pages1_Change
End Sub

Private Sub Spin_Change()
    Count.Text = Spin.Value
End Sub

Private Sub Count_Change()
    If IsNumeric(Count.Text) Then
        If Val(Count.Text) >= Spin.Min And Val(Count.Text) <= Spin.Max Then Spin.Value = Val(Count.Text)
    End If
End Sub

Private Sub Pages1_Change()
    Previous.Enabled = Pages1.Value > 0
    Following.Caption = IIf(Pages1.Value = Pages1.Pages.Count - 1, "Finish", "Next >")
End Sub

Private Sub Previous_Click()
    Pages1.Value = Pages1.Value - 1
End Sub

Private Sub Following_Click()
    If Pages1.Value < Pages1.Pages.Count - 1 Then
        Pages1.Value = Pages1.Value + 1
    Else
        Result = IIf(Small.Value, "small", "large") & " " & Count.Text
        Me.Hide
    End If
End Sub

'== Finder form
'= Caption="Find" Width=220 Height=180
'+ TextBox What 6 6 100 18
'+ ListBox Found 6 30 200 110 ColumnCount=2 ColumnWidths="60;100"
Option Explicit
Private all As Variant

Private Sub UserForm_Initialize()
    all = Sheet1.Range("A1:B5").Value
    What_Change
End Sub

Private Sub What_Change()
    Dim r As Long
    Found.Clear
    For r = 1 To UBound(all, 1)
        If InStr(1, all(r, 1), What.Text, vbTextCompare) > 0 Then
            Found.AddItem all(r, 1)
            Found.List(Found.ListCount - 1, 1) = all(r, 2)
        End If
    Next
    If Found.ListCount > 0 Then Found.ListIndex = 0
End Sub

Private Sub Found_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    L "chosen", Found.Value
End Sub

'== Questions
Option Explicit

Public Function SignsIn() As String
    Dim f As Login
    Away
    Set f = New Login
    f.Keys = "Enter"
    f.Show
    L f.Accepted, f.TName.Text, f.TWord.Text
    Unload f
    Set f = New Login
    f.Keys = "x Enter Esc"
    f.Show
    L f.Accepted, f.TName.Text, f.TWord.Text
    Unload f
    L UserForms.Count
    SignsIn = Logged()
End Function

Private Sub Fields()
    With Entry
        L "[" & .Item.Text & "] [" & .Amount.Text & "]", .Unit.Text, .Paid.Value, "[" & .Told.Caption & "]", .ActiveControl.Name
    End With
End Sub

Public Function Enters() As String
    Dim r As Long, c As Long, s As String
    Away
    Sheet1.Cells.Clear
    Entry.Show vbModeless
    DoEvents
    Hands.Keys "Tab +Tab"
    Hands.Types "sugar": Hands.Keys "Tab": Fields
    Hands.Types "a1.5.2": Fields
    Hands.Keys "Tab Down Tab Space": Fields
    Hands.Keys "%a": Fields
    Hands.Types "milk": Hands.Keys "Tab": Hands.Types "0": Hands.Keys "Tab": Fields
    Hands.Keys "Back": Hands.Types "3": Hands.Keys "Tab": Fields
    Hands.Keys "Down Tab": Fields
    Hands.Keys "Tab Tab Space": Fields
    Unload Entry
    L UserForms.Count
    For r = 1 To 3
        s = ""
        For c = 1 To 4: s = s & " " & S_(Sheet1.Cells(r, c).Value): Next
        L s
    Next
    Enters = Logged()
End Function

Private Function S_(v As Variant) As String
    S_ = Log.S(v)
End Function

Private Function Joined(b As Object) As String
    Dim i As Long
    For i = 0 To b.ListCount - 1
        Joined = Joined & " " & b.List(i) & IIf(b.Selected(i), "*", "")
    Next
End Function

Public Function Moves() As String
    Away
    With Movers
        .Here.Selected(1) = True: .Here.Selected(3) = True
        .Over.Value = True
        L Joined(.Here) & " |" & Joined(.There), .Every.Enabled, .Back.Enabled
        .There.ListIndex = 1: .Back.Value = True
        L Joined(.Here) & " |" & Joined(.There), .There.ListIndex
        .Every.Value = True
        L Joined(.Here) & " |" & Joined(.There), .Every.Enabled, .Back.Enabled
    End With
    Shut
    Moves = Logged()
End Function

Public Function Progresses() As String
    Dim i As Long
    Away
    Progress.Show vbModeless
    For i = 1 To 4
        Progress.Show_ i / 4
        L Progress.Bar.Width, Progress.Box.Caption
    Next
    L Progress.Stopped, Progress.Visible
    Unload Progress
    L UserForms.Count
    Progresses = Logged()
End Function

Public Function Steps_() As String
    Dim f As New Steps
    Away
    f.Show vbModeless
    DoEvents
    L f.Previous.Enabled, f.Following.Caption, f.Pages1.Value, f.ActiveControl.Name, f.Pages1.SelectedItem.ActiveControl Is Nothing
    Hands.Keys "Down": L f.Small.Value, f.Large.Value, f.ActiveControl.Name, f.Pages1.SelectedItem.ActiveControl Is Nothing
    f.Small.SetFocus: Hands.Keys "Down": L f.Small.Value, f.Large.Value, f.ActiveControl.Name
    f.Small.Value = True
    Hands.Keys "Enter": L f.Previous.Enabled, f.Following.Caption, f.Pages1.Value, f.Count.Text
    f.Spin.Value = 4: L f.Count.Text
    f.Count.Text = "9": L f.Spin.Value
    f.Count.Text = "3": L f.Spin.Value
    f.Previous.Value = True: L f.Previous.Enabled, f.Following.Caption, f.Pages1.Value
    f.Following.Value = True: f.Following.Value = True
    L f.Result, f.Visible, UserForms.Count
    Unload f
    Steps_ = Logged()
End Function

Public Function Finds() As String
    Dim names As Variant, i As Long
    Away
    Sheet1.Cells.Clear
    names = Array("Berlin", "Bern", "Madrid", "Oslo", "Bergen")
    For i = 0 To 4: Sheet1.Cells(i + 1, 1).Value = names(i): Sheet1.Cells(i + 1, 2).Value = i * 1.25: Next
    Finder.Show vbModeless
    L Finder.Found.ListCount, Finder.Found.Value
    Hands.Types "ber": L Finder.Found.ListCount, Finder.Found.Text, Finder.Found.Column(1), Finder.Found.List(2, 0)
    Hands.Types "l": L Finder.Found.ListCount, Finder.Found.Text, Finder.Found.List(0, 1)
    Hands.Types "x": L Finder.Found.ListCount, Finder.Found.ListIndex, "[" & Finder.Found.Text & "]", IsNull(Finder.Found.Value)
    Shut
    Finds = Logged()
End Function

Public Function Several_() As String
    Dim a As Login, b As Login, f As Object
    Away
    Set a = New Login: Set b = New Login
    a.TName.Text = "first": b.TName.Text = "second"
    a.Show vbModeless: b.Show vbModeless
    For Each f In UserForms
        L f.Name, f.TName.Text, f.Visible
    Next
    a.Hide: L a.Visible, b.Visible, UserForms.Count
    Unload b: L UserForms.Count, UserForms(0).TName.Text
    Unload a
    Several_ = Logged()
End Function

Public Function Loops() As String
    Dim c As MSForms.Control, n As Long
    Away
    Load Entry
    Entry.Item.Text = "x": Entry.Amount.Text = "1"
    For Each c In Entry.Controls
        Select Case TypeName(c)
            Case "TextBox": c.Text = "": n = n + 1
            Case "ComboBox": c.ListIndex = -1: n = n + 1
            Case "CheckBox": c.Value = True: n = n + 1
            Case "CommandButton": c.Enabled = False: n = n + 1
        End Select
        If TypeOf c Is MSForms.TextBox Then c.BackColor = vbYellow
    Next
    L n, Entry.Item.Text, Entry.Unit.ListIndex, Entry.Paid.Value, Entry.Add.Enabled, Entry.Item.BackColor
    Shut
    Loops = Logged()
End Function
