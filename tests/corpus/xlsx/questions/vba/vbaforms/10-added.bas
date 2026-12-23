' Controls put in while a program runs, events in classes, what controls are and how programs reach them.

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

'== CellButton class
Option Explicit
Private WithEvents mine As MSForms.CommandButton
Private owner As Grid

Public Sub Attach(b As MSForms.CommandButton, g As Grid)
    Set mine = b
    Set owner = g
End Sub

Public Property Get Caption() As String
    Caption = mine.Caption
End Property

Private Sub mine_Click()
    Dim parts() As String
    parts = Split(mine.Tag, ";")
    owner.Told "row " & parts(0) & " column " & parts(1)
End Sub

'== Watcher class
Option Explicit
Public WithEvents Box As MSForms.TextBox
Public WithEvents Tick As MSForms.CheckBox
Public WithEvents Opt As MSForms.OptionButton
Public WithEvents Form As MSForms.UserForm
Public Count As Long

Private Sub Box_Change()
    Count = Count + 1
    L "watched", Box.Name, Box.Text
End Sub

Private Sub Tick_Change()
    L "tick changed", Tick.Value
End Sub

Private Sub Tick_Click()
    L "tick clicked", Tick.Value
End Sub

Private Sub Opt_Click()
    L "option clicked", Opt.Value
End Sub

Private Sub Form_Click()
    L "form clicked"
End Sub

'== Grid form
'= Caption="Grid" Width=240 Height=180
'+ Label Info 6 6 120 18 Caption="Nothing"
'+ Frame Box 6 30 200 100 Caption="Box"
'+ TextBox Inner in Box 6 6 60 18 Value="in"
'+ CheckBox Tick in Box 6 30 60 18 Caption="Tick"
'+ OptionButton Opt in Box 6 54 60 18 Caption="Opt"
'+ ToggleButton Tog in Box 80 6 60 18 Caption="Tog"
'+ CommandButton Go 6 140 60 24 Caption="Go"
'+ MultiPage Pg 130 130 100 48
'+ TextBox OnPage in Pg.Page2 2 2 40 16
Option Explicit

Private made As Collection

Public Function Fill(rows As Long, columns As Long) As Long
    Dim r As Long, c As Long, b As MSForms.CommandButton, one As CellButton
    Set made = New Collection
    For r = 1 To rows
        For c = 1 To columns
            Set b = Me.Controls.Add("Forms.CommandButton.1", "cell_" & r & "_" & c, True)
            b.Left = 10 * c: b.Top = 10 * r: b.Width = 10: b.Height = 10
            b.Caption = r * c: b.Tag = r & ";" & c
            Set one = New CellButton
            one.Attach b, Me
            made.Add one, b.Name
        Next
    Next
    Fill = made.Count
End Function

Public Sub Told(what As String)
    Info.Caption = what
    L "told", what
End Sub

Private Sub Go_Click()
    L "Go"
End Sub

Private Sub UserForm_AddControl(ByVal Control As MSForms.Control)
    L "added", Control.Name, TypeName(Control)
End Sub

Private Sub UserForm_Terminate()
    L "Grid Terminate"
End Sub

'== Questions
Option Explicit

Public Function Buttons() As String
    Dim g As New Grid
    Away
    L g.Fill(2, 2), g.Controls.Count
    g.Controls("cell_1_2").Value = True
    g.Controls("cell_2_2").Value = True
    L g.Info.Caption, g.Info
    g.Go.Value = True
    Unload g
    Set g = Nothing
    Buttons = Logged()
End Function

Public Function Watched() As String
    Dim w As Watcher, v As New Watcher
    Away
    Set w = New Watcher
    Set w.Box = Grid.Inner: Set w.Tick = Grid.Tick: Set w.Opt = Grid.Opt
    Set v.Box = Grid.Inner
    Grid.Inner.Text = "new": L w.Count, v.Count
    Grid.Tick.Value = True: Grid.Opt.Value = True
    Set v.Box = Nothing
    Grid.Inner = "again": L w.Count, v.Count
    Set w = Nothing
    Grid.Inner.Text = "alone"
    L "end"
    Shut
    Watched = Logged()
End Function

Public Function Kinds() As String
    Dim c As Control, s As String, o As Object
    Away
    For Each c In Grid.Controls
        s = c.Name & " " & TypeName(c) & " in " & c.Parent.Name & ":"
        If TypeOf c Is MSForms.TextBox Then s = s & " TextBox"
        If TypeOf c Is MSForms.CheckBox Then s = s & " CheckBox"
        If TypeOf c Is MSForms.OptionButton Then s = s & " OptionButton"
        If TypeOf c Is MSForms.ToggleButton Then s = s & " ToggleButton"
        If TypeOf c Is MSForms.CommandButton Then s = s & " CommandButton"
        If TypeOf c Is MSForms.Label Then s = s & " Label"
        If TypeOf c Is MSForms.Frame Then s = s & " Frame"
        If TypeOf c Is MSForms.MultiPage Then s = s & " MultiPage"
        If TypeOf c Is MSForms.Control Then s = s & " Control"
        If TypeOf c Is MSForms.UserForm Then s = s & " UserForm"
        L s
    Next
    Set o = Grid
    L TypeOf o Is MSForms.UserForm, TypeOf o Is Grid, TypeOf o Is MSForms.Control, TypeName(o)
    L TypeName(Grid.Pg.Pages(0)), TypeOf Grid.Pg.Pages(0) Is MSForms.Page, TypeOf Grid.Pg.Pages(0) Is MSForms.Control
    Shut
    Kinds = Logged()
End Function

Public Function Reached() As String
    Dim c As Control, n As String, i As Long, t As MSForms.TextBox
    Away
    L Grid.Controls.Count, Grid.Box.Controls.Count, Grid.Pg.Pages.Count, Grid.Pg.Pages(1).Controls.Count
    L Grid("Inner"), Grid!Inner, Grid.Controls("Inner").Text, Grid.Box("Inner").Text, Grid.Box!Inner.Text, Grid.Pg(1)("OnPage").Name, Grid.Pg.Page2.Caption
    n = "Ti": n = n & "ck"
    Grid.Controls(n) = True: L Grid.Tick, Grid.Tick.Value
    If Grid.Tick Then L "ticked"
    Grid.Inner = 12: L Grid.Inner + 1, Grid.Inner & "1", TypeName(Grid.Inner.Value), TypeName(Grid.Inner)
    Set t = Grid.Inner: t = "through a variable": L Grid.Inner.Text, t.Name, t Is Grid.Inner, t Is Grid.Controls("Inner")
    For i = 0 To Grid.Controls.Count - 1
        L i, Grid.Controls(i).Name, Grid.Controls(i).TabIndex
    Next
    For Each c In Grid.Box.Controls
        L c.Name
    Next
    L Grid.Info.Parent.Name, Grid.Inner.Parent.Name, Grid.OnPage.Parent.Name, Grid.OnPage.Parent.Parent.Name, TypeName(Grid.OnPage.Parent), TypeName(Grid.Info.Parent)
    With Grid.Controls.Add("Forms.TextBox.1", "Late")
        .Text = "late": .Move 1, 2, 30, 18
    End With
    L Grid.Controls("Late").Text, Grid.Controls("Late").Left, Grid.Controls("Late").TabIndex
    On Error Resume Next
    CallByName Grid, "Late", VbGet: Er "late as a member"
    L CallByName(Grid, "Inner", VbGet).Text: Er "inner as a member"
    Grid.Controls.Remove "Inner": Er "remove a designed one"
    Grid.Controls.Remove "Late": Er "remove a late one"
    L Grid.Controls.Count
    Shut
    Reached = Logged()
End Function

Public Function Order() As String
    Away
    With Grid
        .Go.TabIndex = 0: L .Info.TabIndex, .Box.TabIndex, .Go.TabIndex, .Pg.TabIndex
        .Info.ZOrder 0: L .Controls(0).Name, .Controls(1).Name
        .Go.ZOrder 1: L .Controls(0).Name, .Controls(1).Name
        .Info.Move 1, 2, 3, 4: L .Info.Left, .Info.Top, .Info.Width, .Info.Height
        .Info.Move , 20: L .Info.Left, .Info.Top, .Info.Width, .Info.Height
        On Error Resume Next
        L .Info.OldLeft: Er "place before the last"
        On Error GoTo 0
        .Pg.Pages.Add: L .Pg.Pages.Count, .Pg.Pages(2).Name, .Pg.Pages(2).Caption, .Pg.Value
        .Pg.Pages.Add "Mine", "My page", 0: L .Pg.Pages(0).Name, .Pg.Pages(0).Caption, .Pg.Pages("Mine").Index, .Pg.Value
        .Pg.Pages.Remove "Mine": L .Pg.Pages.Count, .Pg.Value, .Pg.SelectedItem.Name
        .Pg.Value = 2: .Pg.Pages.Remove 2: L .Pg.Pages.Count, .Pg.Value, .Pg.SelectedItem.Name
        On Error Resume Next
        L .Pg.Pages("nobody").Name: Er "no page"
        L .Pg.Pages(7).Name: Er "page 7"
        .Pg.Pages.Clear: Er "clear": L .Pg.Pages.Count, .Pg.Value
        L .Pg.SelectedItem Is Nothing: Er "selected"
    End With
    Shut
    Order = Logged()
End Function
