' Command bars as macros of old use them: Excel's own ones by their names, menus and buttons of macros, which are clicked by Execute; the standard font.
'== Module1
Option Explicit

Dim heard As String

Public Sub Clicked()
    heard = heard & "clicked"
    Dim c As CommandBarControl
    Set c = Application.CommandBars.ActionControl
    If c Is Nothing Then
        heard = heard & ",nothing;"
    Else
        heard = heard & "," & c.Caption & "," & c.Parameter & ";"
    End If
End Sub

Public Sub WithText(t As String)
    heard = heard & t & ";"
End Sub

Private Sub Tell(name As String)
    Dim b As CommandBar
    On Error Resume Next
    Err.Clear
    Set b = Application.CommandBars(name)
    If Err.Number <> 0 Then
        P name & " E" & Err.Number
        Err.Clear
    Else
        P name & " " & b.Index & " type " & b.Type & " position " & b.Position & " protection " & b.Protection & " " & CInt(b.BuiltIn) & CInt(b.Enabled) & CInt(b.Visible) & " " & b.Context & " " & (b.Controls.Count > 0)
    End If
End Sub

Public Function BarsOfExcel() As String
    On Error Resume Next
    Tell "Worksheet Menu Bar"
    Tell "Chart Menu Bar"
    Tell "Standard"
    Tell "Formatting"
    Tell "PivotTable"
    Tell "Chart"
    Tell "Reviewing"
    Tell "Forms"
    Tell "Stop Recording"
    Tell "External Data"
    Tell "Formula Auditing"
    Tell "Full Screen"
    Tell "Circular Reference"
    Tell "Visual Basic"
    Tell "Web"
    Tell "Control Toolbox"
    Tell "Exit Design Mode"
    Tell "Refresh"
    Tell "Watch Window"
    Tell "PivotTable Field List"
    Tell "Borders"
    Tell "Protection"
    Tell "Text To Speech"
    Tell "List"
    Tell "Compare Side by Side"
    Tell "Drawing"
    Tell "Picture"
    Tell "WordArt"
    Tell "Task Pane"
    BarsOfExcel = Done()
End Function

Public Function MenusOfExcel() As String
    Dim r As Variant
    On Error Resume Next
    Tell "Cell"
    Tell "Column"
    Tell "Row"
    Tell "Ply"
    Tell "XLM Cell"
    Tell "Document"
    Tell "Desktop"
    Tell "Nondefault Drag and Drop"
    Tell "AutoFill"
    Tell "Button"
    Tell "Dialog"
    Tell "Series"
    Tell "Plot Area"
    Tell "Floor and Walls"
    Tell "Trendline"
    Tell "Formula Bar"
    Tell "PivotTable Context Menu"
    Tell "Query"
    Tell "Query Layout"
    Tell "AutoCalculate"
    Tell "Object/Plot"
    Tell "Title Bar (Charting)"
    Tell "Layout"
    Tell "Pivot Chart Popup"
    Tell "Phonetic Information"
    Tell "Workbook tabs"
    Tell "List Range Popup"
    Tell "List Range Layout Popup"
    Tell "XML Range Popup"
    Tell "Shapes"
    Tell "Inactive Chart"
    Tell "Excel Control"
    Tell "Curve"
    Tell "Curve Node"
    Tell "Curve Segment"
    Tell "Pictures Context Menu"
    Tell "OLE Object"
    Tell "ActiveX Control"
    Tell "WordArt Context Menu"
    Tell "Rotate Mode"
    Tell "Connector"
    Tell "Built-in Menus"
    Tell "cell"
    Tell "No Such Bar"
    P Application.CommandBars(1).Name
    P Application.CommandBars(3).Name
    P Application.CommandBars(4).Name
    r = Empty: r = Application.CommandBars(0).Name: P r
    r = Empty: r = Application.CommandBars(9999).Name: P r
    P Application.CommandBars.Count > 120
    MenusOfExcel = Done()
End Function

Public Function MenusOfBar() As String
    Dim r As Variant
    On Error Resume Next
    Dim b As CommandBar, c As CommandBarControl
    Set b = Application.CommandBars("Worksheet Menu Bar")
    P b.Controls.Count
    For Each c In b.Controls
    P c.Id & " " & c.Type & " " & TypeName(c) & " " & c.Index & " " & CInt(c.BuiltIn) & CInt(c.Enabled) & CInt(c.Visible) & " " & c.Caption
    Next
    P b.FindControl(Id:=30007).Caption
    P Application.CommandBars.FindControl(Id:=30010).Caption
    P b.FindControl(Id:=30017, Recursive:=True) Is Nothing
    r = Empty: r = TypeName(b.FindControl(Id:=99999)): P r
    r = Empty: r = b.Controls("no such menu").Caption: P r
    P Application.CommandBars.FindControl(Id:=19).Id
    P Application.CommandBars.FindControl(Id:=19).Type
    P Application.CommandBars.FindControl(Id:=19).BuiltIn
    MenusOfBar = Done()
End Function

Public Function OwnMenu() As String
    Dim r As Variant
    On Error Resume Next
    Dim b As CommandBar, m As CommandBarPopup, i As CommandBarButton, n As Long
    heard = ""
    Set b = Application.CommandBars("Worksheet Menu Bar")
    n = b.Controls.Count
    Set m = b.Controls.Add(Type:=msoControlPopup, Before:=n, Temporary:=True)
    P m.Index & " " & (b.Controls.Count - n)
    m.Caption = "&Own menu": P 0
    P b.Controls(n).Caption
    P b.Controls("Own menu").Index
    Set i = m.Controls.Add(Type:=msoControlButton)
    i.Caption = "First": P 0
    i.OnAction = "Clicked": P 0
    i.Parameter = "p1": P 0
    P Right(i.OnAction, 8)
    P i.OnAction Like "'*'!Clicked"
    i.Execute: P 0
    P heard
    heard = ""
    Set i = m.Controls.Add
    P i.Type
    i.Caption = "Second": P 0
    i.OnAction = "'WithText ""a b""'": P 0
    i.Execute: P 0
    P heard
    heard = ""
    i.OnAction = "Module1.Clicked": P 0
    m.Controls("second").Execute: P 0
    P heard
    heard = ""
    i.OnAction = "NoSuchMacro": P 0
    i.Execute: P 0
    P heard
    P m.Controls.Count
    Set i = m.Controls.Add(Before:=1)
    i.Caption = "Zeroth": P 0
    i.BeginGroup = True: P 0
    P m.Controls(1).Caption & m.Controls(2).Caption & m.Controls(3).Caption
    m.Controls(3).Move Before:=1: P 0
    P m.Controls(1).Caption & m.Controls(2).Caption & m.Controls(3).Caption
    P m.Controls(1).Copy(Before:=3).Caption
    P m.Controls(1).Caption & m.Controls(2).Caption & m.Controls(3).Caption & m.Controls(4).Caption
    P TypeName(m.Parent) & " " & TypeName(i.Parent) & " " & i.Parent.Name
    P TypeName(m.CommandBar) & " " & m.CommandBar.Name & " " & m.CommandBar.Type
    P m.CommandBar.Controls.Count
    r = Empty: r = TypeName(m.Controls.Parent): P r
    P TypeName(b.Parent)
    r = Empty: r = m.Controls(0).Caption: P r
    r = Empty: r = m.Controls(9).Caption: P r
    r = Empty: r = m.Controls("none").Caption: P r
    m.Controls("Zeroth").Delete: P 0
    P m.Controls.Count
    r = Empty: r = i.Caption: P r
    m.Delete: P 0
    P b.Controls.Count - n
    r = Empty: r = b.Controls("Own menu").Caption: P r
    OwnMenu = Done()
End Function

Public Function OwnControls() As String
    Dim r As Variant
    On Error Resume Next
    Dim b As CommandBar, c As CommandBarComboBox, d As CommandBarControl, x As CommandBarButton
    heard = ""
    Set b = Application.CommandBars.Add(Name:="FreeSlate own", Temporary:=True)
    P b.Position & " " & b.Type & " " & b.Visible & " " & b.Protection & " " & b.RowIndex & " " & b.AdaptiveMenu & " " & b.Context & " " & b.NameLocal
    P b.Index > 100
    Set c = b.Controls.Add(msoControlDropdown)
    P c.Type & " " & c.Style & " " & c.ListCount & " " & c.ListIndex & " " & c.DropDownLines & " " & c.DropDownWidth & " " & c.ListHeaderCount & " [" & c.Text & "]"
    c.AddItem "one": P 0
    c.AddItem "two": P 0
    P c.ListIndex & "[" & c.Text & "]"
    c.Text = "two": P 0
    P c.ListIndex & "[" & c.Text & "]"
    r = Empty: r = c.List(0): P r
    r = Empty: r = c.List(3): P r
    P c.List(2)
    c.List(2) = "other": P 0
    P c.ListIndex & "[" & c.Text & "]"
    c.ListIndex = 0: P 0
    P c.ListIndex & "[" & c.Text & "]"
    c.ListIndex = 5: P 0
    P c.ListIndex
    c.OnAction = "Clicked": P 0
    c.Caption = "Choice": P 0
    c.Execute: P 0
    P heard
    c.RemoveItem 9: P 0
    Set c = b.Controls.Add(msoControlComboBox)
    c.Text = "typed": P 0
    P c.Text & " " & c.ListIndex & " " & c.ListCount
    Set c = b.Controls.Add(msoControlEdit)
    c.Text = "typed": P 0
    P c.Text
    c.AddItem "x": P 0
    P c.ListCount
    r = Empty: r = TypeName(b.Controls.Add(msoControlLabel)): P r
    r = Empty: r = TypeName(b.Controls.Add(msoControlGauge)): P r
    r = Empty: r = TypeName(b.Controls.Add(99)): P r
    Set d = b.Controls.Add(msoControlButton, 3)
    P d.Id & " " & d.BuiltIn & " " & (d.Caption <> "")
    r = Empty: r = TypeName(b.Controls.Add(msoControlButton, 999999)): P r
    Set x = b.Controls.Add(msoControlButton, , "param")
    P x.Parameter & " " & x.FaceId & " " & x.ShortcutText & " " & x.HyperlinkType & " " & x.BuiltInFace & " " & x.Width & " " & x.Height
    x.ShortcutText = "Ctrl+Q": P 0
    P x.ShortcutText
    x.State = msoButtonMixed: P 0
    P x.State
    x.Visible = False: P 0
    P x.Visible & " " & b.Controls.Count
    P b.FindControl(Tag:="t") Is Nothing
    x.Tag = "t": P 0
    P b.FindControl(Tag:="t").Parameter
    P b.FindControl(Tag:="t", Visible:=True) Is Nothing
    P Application.CommandBars.FindControls(Tag:="none") Is Nothing
    P b.FindControl(Type:=msoControlEdit).Text
    b.Protection = msoBarNoCustomize: P 0
    P b.Protection
    b.Position = msoBarFloating: P 0
    P b.Position
    b.Enabled = False: P 0
    P b.Enabled & " " & b.Visible
    b.Visible = True: P 0
    P b.Visible
    b.Delete: P 0
    r = Empty: r = b.Name: P r
    OwnControls = Done()
End Function

Public Function PopupOfOwn() As String
    On Error Resume Next
    Dim b As CommandBar
    Set b = Application.CommandBars.Add("FreeSlate popup", msoBarPopup, False, True)
    P b.Type & " " & b.Position & " " & b.Visible
    P TypeName(b.Controls.Add(msoControlButton))
    b.Visible = True: P 0
    P b.Visible
    b.Delete: P 0
    Set b = Application.CommandBars.Add(MenuBar:=True, Temporary:=True)
    P b.Type & " " & b.Position & " " & (b.Name <> "")
    b.Delete: P 0
    P TypeName(Application.CommandBars.ActionControl)
    PopupOfOwn = Done()
End Function

Public Function MenusOfCells() As String
    Dim r As Variant
    On Error Resume Next
    Dim b As CommandBar, x As CommandBarButton, n As Long
    Set b = Application.CommandBars("Cell")
    n = b.Controls.Count
    Set x = b.Controls.Add(msoControlButton, , , 1, True)
    x.Caption = "Own command": P 0
    P b.Controls(1).Caption & " " & (b.Controls.Count - n) & " " & CInt(x.BuiltIn)
    b.Reset: P 0
    P b.Controls.Count - n
    r = Empty: r = x.Caption: P r
    MenusOfCells = Done()
End Function

Public Function Fonts() As String
    On Error Resume Next
    P Application.StandardFont <> ""
    P Application.StandardFontSize
    P TypeName(Application.StandardFontSize)
    Fonts = Done()
End Function
