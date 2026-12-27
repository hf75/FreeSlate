' The commands of Excel 4 for what is drawn on sheets: making objects, asking what they are, their order, looks, texts, places and controls.
Dim s As Worksheet

Private Function V(ByVal o As Object, ByVal n As String) As String
    Dim r
    On Error Resume Next
    r = CallByName(o, n, VbGet)
    If Err.Number <> 0 Then
        V = "!"
    ElseIf VarType(r) = vbDouble Then
        V = CStr(Round(r, 1))
    Else
        V = CStr(r)
    End If
    Err.Clear
End Function

Private Function Told_(ByVal r) As String
    Dim i, t
    If IsArray(r) Then
        For i = LBound(r) To UBound(r): t = t & ";" & Told_(r(i)): Next
        Told_ = "{" & Mid(t, 2) & "}"
    ElseIf IsError(r) Then
        Told_ = CStr(r)
    ElseIf VarType(r) = vbDouble Then
        Told_ = CStr(Round(r, 1))
    ElseIf VarType(r) = vbBoolean Then
        Told_ = IIf(r, "T", "F")
    Else
        Told_ = CStr(r)
    End If
End Function

' Runs a command and says what it gives.
Private Function X(ByVal text As String) As String
    Dim r
    On Error Resume Next
    r = ExecuteExcel4Macro(text)
    If Err.Number <> 0 Then X = "E" & Err.Number Else X = Told_(r)
    Err.Clear
End Function

Private Sub Say(ByVal text As String)
    P text & " = " & X(text)
End Sub

' A sheet whose cells are 60 by 15 points.
Private Sub Sheet_()
    Dim w As Workbook, i
    Set w = Workbooks.Add
    Set s = w.Worksheets(1)
    s.Name = "Data"
    w.Styles("Normal").Font.Name = "Arial"
    w.Styles("Normal").Font.Size = 10
    s.Cells.RowHeight = 15
    s.Columns.ColumnWidth = 10.71
    s.Range("A1:A4").Value = Application.Transpose(Array("red", "green", "blue", "gray"))
End Sub

' What an object is, and where it lies from B2 and D5 on.
Private Function Look_(ByVal o As Object) As String
    Look_ = TypeName(o) & " " & V(o, "Name") & " " & Round(o.Left - s.Range("B2").Left, 1) & "," & Round(o.Top - s.Range("B2").Top, 1) & " " & Round(o.Left + o.Width - s.Range("D5").Left, 1) & "," & Round(o.Top + o.Height - s.Range("D5").Top, 1)
End Function

Private Function Last_() As Object
    Set Last_ = s.DrawingObjects(s.DrawingObjects.Count)
End Function

Function Creates_() As String
    Sheet_
    On Error Resume Next
    Say "CREATE.OBJECT(1,""R2C2"",0,0,""R5C4"",0,0)": P Look_(Last_)
    Say "CREATE.OBJECT(2,""R2C2"",0,0,""R5C4"",0,0)": P Look_(Last_)
    Say "CREATE.OBJECT(3,""R2C2"",0,0,""R5C4"",0,0)": P Look_(Last_)
    Say "CREATE.OBJECT(4,""R2C2"",0,0,""R5C4"",0,0)": P Look_(Last_)
    Say "CREATE.OBJECT(6,""R2C2"",0,0,""R5C4"",0,0)": P Look_(Last_)
    Say "CREATE.OBJECT(7,""R2C2"",0,0,""R5C4"",0,0)": P Look_(Last_)
    Say "CREATE.OBJECT(11,""R2C2"",0,0,""R5C4"",0,0)": P Look_(Last_)
    Say "CREATE.OBJECT(12,""R2C2"",0,0,""R5C4"",0,0)": P Look_(Last_)
    Say "CREATE.OBJECT(13,""R2C2"",0,0,""R5C4"",0,0)": P Look_(Last_)
    Say "CREATE.OBJECT(14,""R2C2"",0,0,""R5C4"",0,0)": P Look_(Last_)
    Say "CREATE.OBJECT(16,""R2C2"",0,0,""R5C4"",0,0)": P Look_(Last_)
    Say "CREATE.OBJECT(17,""R2C2"",0,0,""R5C4"",0,0)": P Look_(Last_)
    Say "CREATE.OBJECT(18,""R2C2"",0,0,""R5C4"",0,0)": P Look_(Last_)
    Say "CREATE.OBJECT(19,""R2C2"",0,0,""R5C4"",0,0)": P Look_(Last_)
    Say "CREATE.OBJECT(20,""R2C2"",0,0,""R5C4"",0,0)": P Look_(Last_)
    P TypeName(Selection)
    s.Parent.Close False
    Creates_ = Done
End Function

Function CreateMore_() As String
    Sheet_
    On Error Resume Next
    Say "CREATE.OBJECT(2,""R2C2"",3,4,""R5C4"",-5,6)": P Look_(Last_)
    Say "CREATE.OBJECT(2,""R5C4"",0,0,""R2C2"",0,0)": P Look_(Last_)
    Say "CREATE.OBJECT(1,""R5C4"",0,0,""R2C2"",0,0)": P Look_(Last_)
    Say "CREATE.OBJECT(3,""R2C2"",0,0,""R5C4"",0,0,,FALSE)": P V(Last_.Interior, "ColorIndex")
    Say "CREATE.OBJECT(3,""R2C2"",0,0,""R5C4"",0,0,,TRUE)": P V(Last_.Interior, "ColorIndex")
    Say "CREATE.OBJECT(6,""R2C2"",0,0,""R5C4"",0,0,""Hello"")": P V(Last_, "Text")
    Say "CREATE.OBJECT(7,""R2C2"",0,0,""R5C4"",0,0,""Press"")": P V(Last_, "Caption")
    Say "CREATE.OBJECT(11,""R2C2"",0,0,""R5C4"",0,0,""Check"")": P V(Last_, "Caption")
    Say "CREATE.OBJECT(21,""R2C2"",0,0,""R5C4"",0,0)"
    Say "CREATE.OBJECT(0,""R2C2"",0,0,""R5C4"",0,0)"
    Say "CREATE.OBJECT(2,""R2C2"")": P Look_(Last_)
    Say "CREATE.OBJECT(2)"
    s.Parent.Close False
    CreateMore_ = Done
End Function

Function Polygons_() As String
    Sheet_
    On Error Resume Next
    Say "CREATE.OBJECT(9,""R2C2"",0,0,""R5C4"",0,0,{0,0;10,0;10,10;0,10})": P Look_(Last_): P UBound(Last_.Vertices)
    Say "CREATE.OBJECT(10,""R2C2"",0,0,""R5C4"",0,0,{0,0;10,0;10,10;0,10})": P Look_(Last_): P UBound(Last_.Vertices)
    Say "GET.OBJECT(46)"
    Last_.Select
    Say "GET.OBJECT(46)"
    Say "GET.OBJECT(1)"
    Say "GET.OBJECT(47)"
    Say "EXTEND.POLYGON({200,100;220,140})": P UBound(Last_.Vertices)
    Say "FORMAT.SHAPE(2,FALSE,""R2C2"",30,10)": P Round(Last_.Vertices(2,1) - s.Range("B2").Left, 1) & " " & Round(Last_.Vertices(2,2) - s.Range("B2").Top, 1)
    Say "FORMAT.SHAPE(2,TRUE,""R2C2"",40,20)": P UBound(Last_.Vertices)
    Say "FORMAT.SHAPE(1,FALSE)": P UBound(Last_.Vertices)
    s.Parent.Close False
    Polygons_ = Done
End Function

Function RectangleFacts_() As String
    Sheet_
    On Error Resume Next
    s.Rectangles.Add(s.Range("B2").Left + 2, s.Range("B2").Top + 3, 100, 40).Select
    Selection.Text = "Some words"
    Selection.Characters(1, 4).Font.Bold = True
    Dim n, t, r
    For n = 1 To 79
        Select Case n
            Case 42 To 45, 49
            Case Else
                r = X("GET.OBJECT(" & n & ")")
                t = t & " " & n & ":" & r
        End Select
        If n Mod 13 = 0 Then P t: t = ""
    Next
    P t
    s.Parent.Close False
    RectangleFacts_ = Done
End Function

Function LineFacts_() As String
    Sheet_
    On Error Resume Next
    s.Lines.Add(s.Range("B2").Left, s.Range("B2").Top, s.Range("D5").Left, s.Range("D5").Top).Select
    Selection.ArrowHeadStyle = 3
    Selection.Border.Weight = 4
    Dim n, t, r
    For n = 1 To 79
        Select Case n
            Case 42 To 45, 49
            Case Else
                r = X("GET.OBJECT(" & n & ")")
                t = t & " " & n & ":" & r
        End Select
        If n Mod 13 = 0 Then P t: t = ""
    Next
    P t
    s.Parent.Close False
    LineFacts_ = Done
End Function

Function ButtonFacts_() As String
    Sheet_
    On Error Resume Next
    s.Buttons.Add(s.Range("B2").Left, s.Range("B2").Top, 90, 30).Select
    Selection.Caption = "Press"
    Selection.OnAction = "Module1.Nothing_"
    Dim n, t, r
    For n = 1 To 79
        Select Case n
            Case 42 To 45, 49
            Case Else
                r = X("GET.OBJECT(" & n & ")")
                t = t & " " & n & ":" & r
        End Select
        If n Mod 13 = 0 Then P t: t = ""
    Next
    P t
    s.Parent.Close False
    ButtonFacts_ = Done
End Function

Function ListFacts_() As String
    Sheet_
    On Error Resume Next
    s.ListBoxes.Add(s.Range("B2").Left, s.Range("B2").Top, 90, 60).Select
    Selection.ListFillRange = "Data!$A$1:$A$4"
    Selection.LinkedCell = "Data!$C$1"
    Selection.Value = 2
    Dim n, t, r
    For n = 1 To 79
        Select Case n
            Case 42 To 45, 49
            Case Else
                r = X("GET.OBJECT(" & n & ")")
                t = t & " " & n & ":" & r
        End Select
        If n Mod 13 = 0 Then P t: t = ""
    Next
    P t
    s.Parent.Close False
    ListFacts_ = Done
End Function

Function CheckFacts_() As String
    Sheet_
    On Error Resume Next
    s.CheckBoxes.Add(s.Range("B2").Left, s.Range("B2").Top, 90, 20).Select
    Selection.Caption = "Yes"
    Selection.LinkedCell = "Data!$C$1"
    Selection.Value = 1
    Dim n, t, r
    For n = 1 To 79
        Select Case n
            Case 42 To 45, 49
            Case Else
                r = X("GET.OBJECT(" & n & ")")
                t = t & " " & n & ":" & r
        End Select
        If n Mod 13 = 0 Then P t: t = ""
    Next
    P t
    s.Parent.Close False
    CheckFacts_ = Done
End Function

Function ScrollFacts_() As String
    Sheet_
    On Error Resume Next
    s.ScrollBars.Add(s.Range("B2").Left, s.Range("B2").Top, 90, 20).Select
    Selection.Min = 5: Selection.Max = 50: Selection.LargeChange = 7: Selection.Value = 9
    Dim n, t, r
    For n = 1 To 79
        Select Case n
            Case 42 To 45, 49
            Case Else
                r = X("GET.OBJECT(" & n & ")")
                t = t & " " & n & ":" & r
        End Select
        If n Mod 13 = 0 Then P t: t = ""
    Next
    P t
    s.Parent.Close False
    ScrollFacts_ = Done
End Function

Function DropFacts_() As String
    Sheet_
    On Error Resume Next
    s.DropDowns.Add(s.Range("B2").Left, s.Range("B2").Top, 90, 20).Select
    Selection.ListFillRange = "Data!$A$1:$A$4"
    Selection.DropDownLines = 5
    Dim n, t, r
    For n = 1 To 79
        Select Case n
            Case 42 To 45, 49
            Case Else
                r = X("GET.OBJECT(" & n & ")")
                t = t & " " & n & ":" & r
        End Select
        If n Mod 13 = 0 Then P t: t = ""
    Next
    P t
    s.Parent.Close False
    DropFacts_ = Done
End Function

Function Names_() As String
    Sheet_
    On Error Resume Next
    s.Rectangles.Add 10, 10, 50, 20: s.Ovals.Add 80, 10, 50, 20: s.Lines.Add 10, 60, 60, 80
    s.DrawingObjects(1).Select: s.Range("A1").Select
    P Join(Array(V(s.DrawingObjects(1), "Name"), V(s.DrawingObjects(2), "Name"), V(s.DrawingObjects(3), "Name")), "|")
    Say "SELECT(""Ellipse 2"")": P TypeName(Selection): P X("SELECTION()")
    Say "SELECT(""Rechteck 1, Ellipse 2"")": P TypeName(Selection): P X("SELECTION()")
    Say "SELECT(""Rechteck 1"")": Say "SELECT(""Gerader Verbinder 3"",FALSE)": P TypeName(Selection): P X("SELECTION()")
    Say "SELECT(""2"")": P TypeName(Selection): P X("SELECTION()")
    Say "SELECT(""Nothing 9"")": P TypeName(Selection): P X("SELECTION()")
    Say "SELECT(""R1C1"")": P TypeName(Selection): P X("SELECTION()")
    Say "GET.OBJECT(1)"
    Say "GET.OBJECT(1,""Ellipse 2"")"
    Say "GET.OBJECT(51,""Ellipse 2"")"
    Say "GET.OBJECT(1,""Oval 9"")"
    Say "SELECT(""Ellipse 2"")"
    Say "RENAME.OBJECT(""Egg"")": P X("SELECTION()")
    Say "SELECT(""Egg"")"
    s.Parent.Close False
    Names_ = Done
End Function

Function Order_() As String
    Sheet_
    On Error Resume Next
    s.Rectangles.Add 10, 10, 50, 20: s.Ovals.Add 80, 10, 50, 20: s.Lines.Add 10, 60, 60, 80
    s.DrawingObjects(1).Select: s.Range("A1").Select
    Say "SELECT(""Rechteck 1"")"
    Say "BRING.TO.FRONT()": P s.DrawingObjects("Rectangle 1").ZOrder
    Say "SEND.TO.BACK()": P s.DrawingObjects("Rectangle 1").ZOrder
    Say "DUPLICATE()": P s.DrawingObjects.Count: P Look_(Selection)
    Say "SELECT(""Rechteck 1, Ellipse 2"")"
    Say "GROUP()": P TypeName(Selection): P X("SELECTION()")
    Say "UNGROUP()": P TypeName(Selection): P X("SELECTION()")
    Say "SELECT(""Ellipse 2"")"
    Say "UNGROUP()"
    Say "HIDE.OBJECT()": P V(s.DrawingObjects("Oval 2"), "Visible")
    Say "HIDE.OBJECT(""Ellipse 2"",FALSE)": P V(s.DrawingObjects("Oval 2"), "Visible")
    Say "HIDE.OBJECT(""Ellipse 2, Gerader Verbinder 3"",TRUE)": P V(s.DrawingObjects("Line 3"), "Visible")
    Say "SELECT(""Rechteck 1"")"
    Say "OBJECT.PROPERTIES(3,FALSE)": P V(Selection, "Placement") & V(Selection, "PrintObject")
    Say "OBJECT.PROTECTION(FALSE,FALSE)": P V(Selection, "Locked") & V(Selection, "LockedText")
    Say "ASSIGN.TO.OBJECT(""Nothing_"")": P V(Selection, "OnAction")
    Say "ASSIGN.TO.OBJECT()": P V(Selection, "OnAction")
    Say "EDIT.DELETE()": P s.DrawingObjects.Count
    Say "SELECT(""R1C1"")"
    s.Parent.Close False
    Order_ = Done
End Function

Function Looks_() As String
    Sheet_
    On Error Resume Next
    s.Rectangles.Add 10, 10, 50, 20: s.Lines.Add 10, 60, 60, 80
    s.DrawingObjects(1).Select: s.Range("A1").Select
    Say "SELECT(""Rechteck 1"")"
    Say "PATTERNS(0,1,3,3,TRUE,0,1,5,6,TRUE)": P V(Selection.Border, "LineStyle") & " " & V(Selection.Border, "ColorIndex") & " " & V(Selection.Border, "Weight") & " " & V(Selection, "Shadow") & " " & V(Selection.Interior, "Pattern") & " " & V(Selection.Interior, "ColorIndex") & " " & V(Selection, "RoundedCorners")
    Say "PATTERNS(0,2,4,1,FALSE,0,3,5,6,FALSE)": P V(Selection.Border, "LineStyle") & " " & V(Selection.Border, "ColorIndex") & " " & V(Selection.Border, "Weight") & " " & V(Selection, "Shadow") & " " & V(Selection.Interior, "Pattern") & " " & V(Selection.Interior, "ColorIndex") & " " & V(Selection.Interior, "PatternColorIndex") & " " & V(Selection, "RoundedCorners")
    Say "PATTERNS(2,,,,,2)": P V(Selection.Border, "LineStyle") & " " & V(Selection.Interior, "ColorIndex")
    Say "PATTERNS(1,,,,,1)": P V(Selection.Border, "LineStyle") & " " & V(Selection.Interior, "ColorIndex")
    Say "SELECT(""Gerader Verbinder 2"")"
    Say "PATTERNS(0,1,3,4,3,1,3)": P V(Selection.Border, "ColorIndex") & " " & V(Selection.Border, "Weight") & " " & V(Selection, "ArrowHeadWidth") & " " & V(Selection, "ArrowHeadLength") & " " & V(Selection, "ArrowHeadStyle")
    Say "PATTERNS(,,,,1,3,2)": P V(Selection, "ArrowHeadWidth") & " " & V(Selection, "ArrowHeadLength") & " " & V(Selection, "ArrowHeadStyle")
    Say "PATTERNS(,,,,2,2,1)": P V(Selection, "ArrowHeadWidth") & " " & V(Selection, "ArrowHeadLength") & " " & V(Selection, "ArrowHeadStyle")
    s.Parent.Close False
    Looks_ = Done
End Function

Function Texts_() As String
    Sheet_
    On Error Resume Next
    s.TextBoxes.Add(10, 10, 150, 40).Text = "One two three"
    Say "SELECT(""Textfeld 1"")"
    P V(s.DrawingObjects(1), "Name")
    s.DrawingObjects(1).Select
    Say "TEXT.BOX(""Four"",,5,3)": P V(Selection, "Text")
    Say "TEXT.BOX(""New"")": P V(Selection, "Text")
    Say "TEXT.BOX("" more"",,4,0)": P V(Selection, "Text")
    Say "GET.OBJECT(12)"
    Say "GET.OBJECT(12,,2,3)"
    Say "FORMAT.FONT(""Courier New"",14,TRUE,TRUE,TRUE,FALSE,3)": P V(Selection.Font, "Name") & " " & V(Selection.Font, "Size") & " " & V(Selection.Font, "FontStyle") & " " & V(Selection.Font, "Underline") & " " & V(Selection.Font, "ColorIndex")
    Say "FORMAT.FONT(,20,,,,,,,,,1,3)": P V(Selection.Characters(1, 3).Font, "Size") & " " & V(Selection.Characters(4, 3).Font, "Size")
    Say "ALIGNMENT(3,,2)": P V(Selection, "HorizontalAlignment") & " " & V(Selection, "VerticalAlignment")
    Say "ALIGNMENT(4,,3,3)": P V(Selection, "HorizontalAlignment") & " " & V(Selection, "VerticalAlignment") & " " & V(Selection, "Orientation")
    s.Parent.Close False
    Texts_ = Done
End Function

Function Moves_() As String
    Sheet_
    On Error Resume Next
    s.Rectangles.Add(s.Range("B2").Left, s.Range("B2").Top, 50, 20).Select
    Say "FORMAT.MOVE(5,6,""R3C3"")": P Look_(Selection)
    Say "FORMAT.MOVE(5,6)": P Look_(Selection)
    Say "FORMAT.SIZE(70,40)": P Look_(Selection)
    Say "FORMAT.SIZE(5,6,""R9C6"")": P Look_(Selection)
    Say "FORMAT.SIZE(5,6,""R1C1"")": P Look_(Selection)
    s.Parent.Close False
    Moves_ = Done
End Function

Function Controls_() As String
    Sheet_
    On Error Resume Next
    s.CheckBoxes.Add(10, 10, 90, 20).Select
    Say "CHECKBOX.PROPERTIES(1,""R1C3"",""y"",,TRUE)": P V(Selection, "Value") & " " & V(Selection, "LinkedCell") & " " & V(Selection, "Accelerator") & " " & V(Selection, "Display3DShading")
    Say "CHECKBOX.PROPERTIES(2)": P V(Selection, "Value")
    Say "CHECKBOX.PROPERTIES(FALSE)": P V(Selection, "Value")
    Say "CHECKBOX.PROPERTIES(#N/A)": P V(Selection, "Value")
    s.ListBoxes.Add(110, 10, 90, 60).Select
    Say "LISTBOX.PROPERTIES(""R1C1:R4C1"",""R2C3"",,1,TRUE)": P V(Selection, "ListFillRange") & " " & V(Selection, "LinkedCell") & " " & V(Selection, "MultiSelect") & " " & V(Selection, "ListCount")
    Say "LISTBOX.PROPERTIES(,,,0)": P V(Selection, "MultiSelect")
    Say "SET.CONTROL.VALUE(3)": P V(Selection, "Value")
    Say "ADD.LIST.ITEM(""pink"")": P V(Selection, "ListCount") & V(Selection, "ListFillRange")
    Selection.ListFillRange = ""
    Say "ADD.LIST.ITEM(""pink"")": P V(Selection, "ListCount")
    Say "ADD.LIST.ITEM(""lilac"",1)": P V(Selection, "ListCount") & Selection.List(1)
    Say "SET.LIST.ITEM(""mint"",2)": P Selection.List(2)
    Say "SELECT.LIST.ITEM(2)": P V(Selection, "Value")
    Say "REMOVE.LIST.ITEM(1)": P V(Selection, "ListCount")
    Say "REMOVE.LIST.ITEM(0)": P V(Selection, "ListCount")
    s.DropDowns.Add(210, 10, 90, 20).Select
    Say "LISTBOX.PROPERTIES(""R1C1:R4C1"",""R3C3"",5)": P V(Selection, "ListFillRange") & " " & V(Selection, "LinkedCell") & " " & V(Selection, "DropDownLines")
    s.ScrollBars.Add(210, 50, 90, 20).Select
    Say "SCROLLBAR.PROPERTIES(7,2,40,3,9,""R4C3"",TRUE)": P V(Selection, "Value") & " " & V(Selection, "Min") & " " & V(Selection, "Max") & " " & V(Selection, "SmallChange") & " " & V(Selection, "LargeChange") & " " & V(Selection, "LinkedCell")
    s.Buttons.Add(310, 50, 90, 20).Select
    Say "PUSHBUTTON.PROPERTIES(TRUE,FALSE,FALSE,FALSE,""p"")": P V(Selection, "Accelerator")
    Say "ENABLE.OBJECT(,FALSE)": P V(Selection, "Enabled")
    s.Labels.Add(310, 90, 90, 20).Select
    Say "LABEL.PROPERTIES(""l"")": P V(Selection, "Accelerator")
    s.Parent.Close False
    Controls_ = Done
End Function

Function MovesTo_() As String
    Sheet_
    On Error Resume Next
    s.Rectangles.Add(s.Range("B2").Left, s.Range("B2").Top, 50, 20).Select
    Say "FORMAT.MOVE(5,6,!R3C3)": P Look_(Selection)
    Say "FORMAT.SIZE(5,6,!R9C6)": P Look_(Selection)
    Say "FORMAT.SIZE(5,6,!R1C1)": P Look_(Selection)
    Say "FORMAT.MOVE(,,!R2C2)": P Look_(Selection)
    Say "FORMAT.MOVE(7)": P Look_(Selection)
    Say "FORMAT.SIZE(33)": P Look_(Selection)
    s.Parent.Close False
    MovesTo_ = Done
End Function

Function Linked_() As String
    Sheet_
    On Error Resume Next
    s.CheckBoxes.Add(10, 10, 90, 20).Select
    Say "CHECKBOX.PROPERTIES(1,!R1C3)": P V(Selection, "Value") & " " & V(Selection, "LinkedCell")
    s.ListBoxes.Add(110, 10, 90, 60).Select
    Say "LISTBOX.PROPERTIES(!R1C1:R4C1,!R2C3,,2)": P V(Selection, "ListFillRange") & " " & V(Selection, "LinkedCell") & " " & V(Selection, "MultiSelect") & " " & V(Selection, "ListCount")
    Say "LISTBOX.PROPERTIES(,,,3)": P V(Selection, "MultiSelect")
    Say "GET.OBJECT(77)"
    Say "GET.OBJECT(78)"
    Say "LISTBOX.PROPERTIES(,,,1)": P V(Selection, "MultiSelect")
    Say "GET.OBJECT(77)"
    Say "GET.OBJECT(72,,2)"
    Say "GET.OBJECT(72,,3,4)"
    Say "SET.CONTROL.VALUE(3)": P V(Selection, "Value")
    Say "GET.OBJECT(62)"
    s.DropDowns.Add(210, 10, 90, 20).Select
    Say "LISTBOX.PROPERTIES(!R1C1:R4C1,!R3C3,5)": P V(Selection, "ListFillRange") & " " & V(Selection, "LinkedCell") & " " & V(Selection, "DropDownLines")
    s.ScrollBars.Add(210, 50, 90, 20).Select
    Say "SCROLLBAR.PROPERTIES(7,2,40,3,9,!R4C3,TRUE)": P V(Selection, "Value") & " " & V(Selection, "Min") & " " & V(Selection, "Max") & " " & V(Selection, "LinkedCell")
    s.Parent.Close False
    Linked_ = Done
End Function
