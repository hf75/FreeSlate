' Each in a workbook of its own
Function Added() As String
    Dim d As Object, b As Object, i As Long
    On Error Resume Next
    P ActiveDialog Is Nothing
    P DialogSheets.Count
    Set d = DialogSheets.Add
    P TypeName(d)
    P d.Name
    P DialogSheets.Count & " " & Sheets.Count & " " & Worksheets.Count
    P ActiveSheet.Name = d.Name
    P d.Index
    P d.Type
    P Sheets(d.Name).Type
    P d.CodeName
    P d.Visible
    P d.ProtectContents
    P TypeName(d.DialogFrame)
    P d.DialogFrame.Name
    P d.DialogFrame.Caption
    P d.DialogFrame.Text
    P d.DialogFrame.OnAction
    P d.DialogFrame.Left & " " & d.DialogFrame.Top & " " & d.DialogFrame.Width & " " & d.DialogFrame.Height
    P d.Buttons.Count
    For Each b In d.Buttons
        P b.Name & " " & b.Caption & " " & b.Left & " " & b.Top & " " & b.Width & " " & b.Height
        P b.DefaultButton & " " & b.CancelButton & " " & b.DismissButton & " " & b.HelpButton
        P b.Accelerator
        P b.Enabled
        P b.OnAction
    Next
    P d.DefaultButton
    P d.Focus
    P d.Shapes.Count
    P d.DrawingObjects.Count
    P d.Shapes(1).Name
    P d.Cells(1, 1).Address
    P d.Range("A1").Address
    P d.Hide
    Added = Done
End Function

Function Boxes() As String
    Dim d As Object, e As Object
    On Error Resume Next
    Set d = DialogSheets.Add
    Set e = d.EditBoxes.Add(90, 50, 60, 18)
    P TypeName(e)
    P e.Name
    P e.Text
    P e.Caption
    P e.InputType
    P e.MultiLine
    P e.PasswordEdit
    P e.DisplayVerticalScrollBar
    P e.LinkedObject
    P e.Enabled
    P e.Left & " " & e.Top & " " & e.Width & " " & e.Height
    e.Text = "abc"
    P e.Text & " " & e.Caption
    e.Caption = "xyz"
    P e.Text
    e.InputType = 2
    P e.InputType
    e.InputType = 9
    P e.InputType
    e.MultiLine = True
    P e.MultiLine
    e.PasswordEdit = True
    P e.PasswordEdit
    e.DisplayVerticalScrollBar = True
    P e.DisplayVerticalScrollBar
    P d.EditBoxes.Count
    P d.EditBoxes(1).Text
    P d.EditBoxes("nix").Text
    d.Focus = e.Name
    P d.Focus
    d.Focus = "nix"
    P d.Focus
    d.DefaultButton = d.Buttons(2).Name
    P d.DefaultButton
    P d.Buttons(1).DefaultButton & " " & d.Buttons(2).DefaultButton
    d.Buttons(1).DefaultButton = True
    P d.DefaultButton
    P d.Buttons(1).DefaultButton & " " & d.Buttons(2).DefaultButton
    d.Buttons(2).DismissButton = True
    P d.Buttons(1).DismissButton & " " & d.Buttons(2).DismissButton
    d.Buttons(1).CancelButton = True
    P d.Buttons(1).CancelButton & " " & d.Buttons(2).CancelButton
    d.Buttons(1).HelpButton = True
    P d.Buttons(1).HelpButton & " " & d.Buttons(2).HelpButton
    d.Buttons(1).Accelerator = "k"
    P d.Buttons(1).Accelerator
    d.DialogFrame.Caption = "Who?"
    P d.DialogFrame.Caption & " " & d.DialogFrame.Text
    d.DialogFrame.Width = 200
    P d.DialogFrame.Width
    Boxes = Done
End Function

Function Others() As String
    Dim d As Object, c As Object
    On Error Resume Next
    Set d = DialogSheets.Add
    Set c = d.CheckBoxes.Add(90, 50, 60, 18)
    P TypeName(c) & " " & c.Name & " " & c.Caption & " " & c.Value & " " & c.Accelerator
    c.Value = True
    P c.Value
    Set c = d.OptionButtons.Add(90, 70, 60, 18)
    P TypeName(c) & " " & c.Name & " " & c.Caption & " " & c.Value
    Set c = d.GroupBoxes.Add(90, 90, 60, 40)
    P TypeName(c) & " " & c.Name & " " & c.Caption
    Set c = d.Labels.Add(90, 130, 60, 18)
    P TypeName(c) & " " & c.Name & " " & c.Caption
    Set c = d.ListBoxes.Add(160, 50, 60, 60)
    P TypeName(c) & " " & c.Name & " " & c.ListCount & " " & c.ListIndex & " " & c.Value
    P c.LinkedObject
    c.AddItem "one"
    c.AddItem "two"
    c.ListIndex = 2
    P c.Value & " " & c.ListCount & " " & c.List(2) & " " & c.Text
    Set c = d.DropDowns.Add(160, 110, 60, 18)
    P TypeName(c) & " " & c.Name & " " & c.ListCount & " " & c.Caption
    P c.Text
    Set c = d.DropDowns.Add(160, 130, 60, 18, True)
    P TypeName(c) & " " & c.Name & " " & c.ListCount & " " & c.Caption
    P c.Text
    c.AddItem "red"
    c.Text = "blue"
    P c.Text & " " & c.ListIndex
    Set c = d.ScrollBars.Add(230, 50, 12, 60)
    P TypeName(c) & " " & c.Name & " " & c.Min & " " & c.Max & " " & c.Value & " " & c.SmallChange & " " & c.LargeChange
    Set c = d.Spinners.Add(250, 50, 12, 30)
    P TypeName(c) & " " & c.Name & " " & c.Min & " " & c.Max & " " & c.Value
    P d.DrawingObjects.Count
    P TypeName(d.DrawingObjects(1)) & " " & TypeName(d.DrawingObjects(2)) & " " & TypeName(d.DrawingObjects(4))
    P d.Shapes(1).Type & " " & d.Shapes(2).Type & " " & d.Shapes(2).FormControlType
    P TypeName(d.Shapes(1).OLEFormat.Object)
    P d.Buttons.Add(90, 150, 60, 18).Caption
    P d.Buttons(3).DismissButton & " " & d.Buttons(3).DefaultButton
    P Modules.Count
    P TypeName(Modules.Add)
    P Modules.Count
    P Sheets.Count
    P ThisWorkbook.Modules.Count
    Others = Done
End Function
