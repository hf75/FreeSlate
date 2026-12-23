' Lists of list boxes and combo boxes: filled, read, chosen from, their columns, arrays and cells.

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

'== Lists form
'= Caption="Lists" Width=250 Height=200
'+ ListBox A 6 6 100 60
'+ ListBox M 6 72 100 60 MultiSelect=1
'+ ListBox X 6 138 100 60 MultiSelect=2
'+ ComboBox C 112 6 100 18
'+ ComboBox D 112 30 100 18 Style=2
'+ ListBox T 112 60 100 60 ColumnCount=3
Option Explicit

'== Questions
Option Explicit

Private Sub State(c As Object)
    On Error Resume Next
    L "count", c.ListCount, "index", c.ListIndex, "value", c.Value, "text [" & c.Text & "]"
    Er "state"
End Sub

Private Sub All(c As Object)
    Dim i As Long, j As Long, t As String, v As Variant
    On Error Resume Next
    For i = 0 To c.ListCount - 1
        If i > 0 Then t = t & " / "
        For j = 0 To Abs(c.ColumnCount) - 1
            Err.Clear
            v = c.List(i, j)
            If j > 0 Then t = t & ", "
            If Err.Number <> 0 Then t = t & "E" & Err.Number Else t = t & S(v) & ":" & VarType(v)
        Next
    Next
    Err.Clear
    L t
End Sub

Public Function Adding() As String
    Away
    With Lists.A
        .AddItem "b": .AddItem "c": .AddItem "a", 0: All Lists.A
        State Lists.A
        On Error Resume Next
        .AddItem "x", 9: Er "add at 9"
        .AddItem "end", 3: Er "add at 3"
        .AddItem "neg", -1: Er "add at -1"
        .AddItem: Er "add nothing"
        .AddItem 5: Er "add 5"
        .AddItem 2.5: .AddItem True: .AddItem Null: Er "add Null"
        .AddItem Empty: Er "add Empty"
        .AddItem #1/2/2020#
        .AddItem Array(1, 2): Er "add an array"
        All Lists.A
        .RemoveItem 99: Er "remove 99"
        .RemoveItem -1: Er "remove -1"
        .RemoveItem 1: Er "remove 1"
        All Lists.A
        .ListIndex = 2: State Lists.A
        .RemoveItem 0: State Lists.A
        .RemoveItem 1: State Lists.A
        .ListIndex = 1
        .AddItem "first", 0: State Lists.A
        .Clear: State Lists.A
    End With
    Shut
    Adding = Logged()
End Function

Public Function Choosing() As String
    Dim v As Variant
    Away
    With Lists.A
        .List = Array("one", "two", "three")
        State Lists.A
        .ListIndex = 1: State Lists.A
        .Value = "three": State Lists.A
        .Text = "one": State Lists.A
        On Error Resume Next
        .Value = "nobody": Er "value": State Lists.A
        .ListIndex = 9: Er "index 9": State Lists.A
        .ListIndex = -2: Er "index -2"
        .ListIndex = -1: State Lists.A
        .Text = "nobody": Er "text": State Lists.A
        .Value = "ONE": Er "capitals": State Lists.A
        .Value = Null: Er "null": State Lists.A
        .Value = "": Er "empty": State Lists.A
        .Selected(1) = True: Er "selected": State Lists.A
        .Selected(1) = False: Er "deselected": State Lists.A
        L .Selected(0), .Selected(1)
        L .Selected(9): Er "selected 9"
        L .List(9): Er "list 9"
        L .List(0, 5): Er "column 5"
        L .List(-1): Er "list -1"
        L .List(0, 1): Er "column 1"
        .List(1) = "TWO": L .List(1), .Value
        .List(3) = "four": Er "list 3 to 4"
        L .Column(0, 1), IsArray(.Column), IsArray(.List)
        .TopIndex = 1: Er "top": L .TopIndex
        .TopIndex = 99: Er "top 99": L .TopIndex
    End With
    Shut
    Choosing = Logged()
End Function

Public Function Arrays() As String
    Dim a(1 To 3, 1 To 2) As Variant, i As Long, v As Variant, b(0 To 1) As String, r(1 To 3, 1 To 1) As Variant
    Away
    For i = 1 To 3: a(i, 1) = "r" & i: a(i, 2) = i * 1.5: Next
    With Lists.T
        .List = a: All Lists.T: State Lists.T
        v = .List: L LBound(v, 1), UBound(v, 1), LBound(v, 2), UBound(v, 2), v(1, 0), v(1, 1), TypeName(v), VarType(v(1, 1))
        L VarType(v(1, 0)), VarType(v(1, 1))
        .Column = a: All Lists.T: L .ListCount
        v = .Column: L LBound(v, 1), UBound(v, 1), LBound(v, 2), UBound(v, 2)
        b(0) = "s0": b(1) = "s1"
        .List = b: All Lists.T
        On Error Resume Next
        .List = "text": Er "a text": All Lists.T
        .List = Array(): Er "nothing": L .ListCount
        .List = Array(Array(1, 2), Array(3, 4)): Er "arrays in arrays": All Lists.T
        .Clear
        Sheet1.Range("A1:C2").Value = Array(1, "x", 2.5)
        .List = Sheet1.Range("A1:C2").Value: Er "cells": All Lists.T
        .List() = Sheet1.Range("A1:C2").Value: Er "cells": L .ListCount
        .List = Sheet1.Range("A1").Value: Er "one cell": L .ListCount
        r(1, 1) = 1: r(2, 1) = "x": r(3, 1) = 2.5
        .List = r: Er "one column of three": All Lists.T
        .Clear
        .AddItem "x": .List(0, 1) = "y": .List(0, 2) = 5: Er "third"
        .List(0, 3) = "z": Er "fourth"
        .List(0, 9) = "z9": Er "tenth"
        .List(0, 10) = "z10": Er "eleventh"
        All Lists.T
        L .List(0, 9)
        .Column(1, 0) = "col": L .List(0, 1)
        v = .Column(1): Er "one column": L IsArray(v), v
        .ListIndex = 0
        L .Column(0), .Column(1), .Column(2): Er "columns of the chosen"
        L .List(0)
    End With
    Shut
    Arrays = Logged()
End Function

Public Function Columns() As String
    Dim w As Variant
    Away
    With Lists.T
        .AddItem "k1": .List(0, 1) = "v1": .List(0, 2) = "w1"
        .AddItem "k2": .List(1, 1) = "v2": .List(1, 2) = "w2"
        .ListIndex = 1
        L .BoundColumn, .TextColumn, .Value, .Text
        .BoundColumn = 2: L .Value, .Text
        .BoundColumn = 0: L .Value, .Text
        .TextColumn = 2: L .Value, .Text
        .TextColumn = 0: L .Value, .Text
        .BoundColumn = 3: .Value = "w1": L .ListIndex, .Value, .Text
        On Error Resume Next
        .TextColumn = 5: Er "text column": L .Text: Er "text"
        .BoundColumn = 5: Er "bound column": L .Value: Er "value"
        .ColumnCount = -1: Er "columns -1": L .ColumnCount
        .ColumnCount = 0: Er "columns 0": L .ColumnCount, .ListCount
        .ColumnCount = 2
        .ColumnWidths = "20;30": L .ColumnWidths
        Err.Clear
        For Each w In Array("20 pt;30 pt", "1 cm", "20;30;40", "1,5", "20 Pt;30 Pt", "20;", ";20", "-5", "20:30", "20 mm", "1 cm;30", "0", "0;20;0")
            .ColumnWidths = "7": Err.Clear
            .ColumnWidths = w: Er CStr(w): L w, .ColumnWidths
        Next
        .ColumnWidths = "": L "[" & .ColumnWidths & "]"
        .ColumnWidths = "x": Er "widths": L "[" & .ColumnWidths & "]"
        .ColumnWidths = "0;50": L .ColumnWidths
        .ColumnWidths = "10,5;20.5": Er "with a comma": L .ColumnWidths
    End With
    Shut
    Columns = Logged()
End Function

Public Function Several() As String
    Dim i As Long, s As String
    Away
    With Lists.M
        .List = Array("a", "b", "c", "d")
        .Selected(1) = True: .Selected(3) = True
        State Lists.M
        For i = 0 To .ListCount - 1: s = s & IIf(.Selected(i), "1", "0"): Next
        L s, .ListIndex, IsNull(.Value)
        .ListIndex = 0: L .Selected(0), .ListIndex
        On Error Resume Next
        .Value = "b": Er "value": State Lists.M
        .Selected(9) = True: Er "selected 9"
        .RemoveItem 1: L .Selected(0), .Selected(1), .Selected(2), .ListIndex
        .MultiSelect = 0: L .ListIndex, .Selected(1), .Selected(2)
    End With
    With Lists.X
        .List = Array("a", "b", "c", "d")
        .Selected(0) = True: .Selected(2) = True
        L .Selected(0), .Selected(1), .Selected(2), .ListIndex, .ListCount
        .AddItem "new", 1: L .Selected(0), .Selected(1), .Selected(2), .Selected(3)
        .Clear: L .ListCount, .ListIndex
    End With
    Shut
    Several = Logged()
End Function

Public Function Combos() As String
    Away
    With Lists.C
        .List = Array("one", "two", "three")
        State Lists.C
        .Text = "tw": State Lists.C: L .MatchFound
        .Text = "two": State Lists.C: L .MatchFound
        .Value = "THREE": State Lists.C: L .MatchFound
        .ListIndex = 0: State Lists.C
        .Value = "": State Lists.C
        .ListIndex = 1: .RemoveItem 1: State Lists.C
        .Value = 5: State Lists.C: L TypeName(.Value)
        .Clear: State Lists.C
        On Error Resume Next
        .MatchRequired = True
        .Text = "nobody": Er "required": State Lists.C
        .Value = Null: Er "null": State Lists.C
    End With
    With Lists.D
        .List = Array("one", "two", "three")
        State Lists.D
        .Text = "two": State Lists.D
        On Error Resume Next
        .Text = "nobody": Er "text": State Lists.D
        .Value = "nobody": Er "value": State Lists.D
        .Value = "": Er "empty": State Lists.D
        .ListIndex = 2: State Lists.D
        .ListIndex = -1: State Lists.D
        .Value = "ONE": Er "capitals": State Lists.D
        .ListIndex = 7: Er "index": State Lists.D
    End With
    Shut
    Combos = Logged()
End Function

Public Function CombosWithColumns() As String
    Away
    With Lists.C
        .ColumnCount = 3
        .AddItem 1: .List(0, 1) = "Smith": .List(0, 2) = "John"
        .AddItem 2: .List(1, 1) = "Doe": .List(1, 2) = "Jane"
        .TextColumn = 2: .BoundColumn = 1
        .ListIndex = 1: State Lists.C: L TypeName(.Value), .Column(2), .Column(1, 0)
        On Error Resume Next
        .Value = 1: Er "1": State Lists.C
        .Text = "Doe": Er "Doe": State Lists.C
        .Value = "7": Er "7": State Lists.C
        .Text = "None": Er "None": State Lists.C
        .ColumnWidths = "0;50;50"
        .TextColumn = -1: .ListIndex = 0: Er "first shown": State Lists.C
        .TextColumn = 0: Er "text by number": State Lists.C
        .BoundColumn = 0: Er "bound to the number": State Lists.C
        .Value = 1: Er "number 1": State Lists.C
    End With
    Shut
    CombosWithColumns = Logged()
End Function

Public Function FromCells() As String
    Away
    Sheet1.Cells.ClearContents
    Sheet1.Range("A1:C1").Value = Array("Name", "Number", "When")
    Sheet1.Range("A2:C2").Value = Array("Apple", 1.5, 44000)
    Sheet1.Range("A3:C3").Value = Array("Pear", 20, 44001)
    Sheet1.Range("A4:C4").Value = Array("Plum", "=B3*2", 44002)
    With Lists.T
        .RowSource = "Sheet1!A2:C4": All Lists.T: State Lists.T
        L .RowSource
        .ListIndex = 1: State Lists.T
        On Error Resume Next
        .AddItem "x": Er "add"
        .RemoveItem 0: Er "remove"
        .Clear: Er "clear"
        .List(0, 0) = "changed": Er "change": L Sheet1.Range("A2").Value
        .List = Array("a"): Er "list"
        Err.Clear
        Sheet1.Range("A3").Value = "Quince": L .List(1, 0), .ListIndex, .Value
        Sheet1.Range("B2").Value = 7: L .List(0, 1)
        .ColumnHeads = True: L .ListCount, .List(0, 0)
        .RowSource = "": L .ListCount, .ListIndex
        .RowSource = "A2:A3": Er "no sheet": L .ListCount, .RowSource
        .RowSource = "nowhere": Er "nowhere": L .ListCount, "[" & .RowSource & "]"
        ThisWorkbook.Names.Add "Fruits", "=Sheet1!$A$2:$B$4"
        .RowSource = "Fruits": Er "a name": L .ListCount, .RowSource
        .RowSource = "[Questions.xlsm]Sheet1!$A$2:$A$4": Er "external": L .ListCount, .RowSource
        .RowSource = "'Sheet1'!A:A": Er "a whole column": L .ListCount
    End With
    Shut
    FromCells = Logged()
End Function

Public Function Following() As String
    Away
    Sheet1.Cells.ClearContents
    Sheet1.Range("A1").Value = "Apple": Sheet1.Range("A2").Value = "Pear": Sheet1.Range("A3").Value = "Plum"
    Sheet1.Range("B1").Value = 1: Sheet1.Range("B2").Value = 2: Sheet1.Range("B3").Value = 3
    With Lists.T
        .RowSource = "Sheet1!A1:B3"
        .ListIndex = 1: State Lists.T
        Sheet1.Range("A3").Value = "Peach": State Lists.T
        Sheet1.Range("B2").Value = 22: State Lists.T
        Sheet1.Range("A2").Value = "Quince": State Lists.T
        Sheet1.Range("D9").Value = 1: State Lists.T
    End With
    With Lists.C
        .RowSource = "Sheet1!A1:B3"
        .ListIndex = 1: State Lists.C
        Sheet1.Range("A3").Value = "Cherry": State Lists.C
        Sheet1.Range("A2").Value = "Melon": State Lists.C
    End With
    Shut
    Following = Logged()
End Function

Public Function Matching() As String
    Away
    With Lists.C
        .List = Array("10", "9", "Zebra", "apple", "Apple pie", "")
        .Value = "apple": State Lists.C
        .Value = "APPLE PIE": State Lists.C
        .Value = 9: State Lists.C
        .Value = " 9": State Lists.C
        .Text = "ap": State Lists.C: L .MatchFound
        .Value = "": State Lists.C
        .List(0) = 10: .Value = 10: State Lists.C: L TypeName(.List(0)), TypeName(.Value)
        .Value = "10": State Lists.C
        .List = Array("dup", "dup", "x"): .ListIndex = 1: State Lists.C
        .Value = "dup": State Lists.C
    End With
    Shut
    Matching = Logged()
End Function
