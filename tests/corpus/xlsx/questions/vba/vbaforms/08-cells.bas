' Controls whose values stand in cells, and lists from cells.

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

'== Sheet1
Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    L "cell", Target.Address(False, False), Target.Cells(1, 1).Value
End Sub

'== Bound form
'= Caption="Bound" Width=250 Height=200
'+ TextBox T1 6 6 80 18 ControlSource="Sheet1!A1"
'+ CheckBox K1 6 30 80 18 ControlSource="Sheet1!A2"
'+ ListBox L1 6 54 80 60 ControlSource="Sheet1!A3" RowSource="Sheet1!C1:C4"
'+ ScrollBar S1 92 6 80 12 ControlSource="Sheet1!A4"
'+ ComboBox D1 92 30 80 18 ControlSource="Sheet1!A5" RowSource="Sheet1!C1:D4" ColumnCount=2 BoundColumn=2
'+ TextBox T2 92 54 80 18
Option Explicit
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
Private Sub UserForm_Initialize()
    L "Initialize", T1.Text, K1.Value, L1.ListIndex, S1.Value, D1.Text
End Sub

'== Questions
Option Explicit

Private Sub Fill()
    Away
    Application.EnableEvents = False
    Sheet1.Cells.ClearContents
    Sheet1.Range("A1").Value = 12.5
    Sheet1.Range("A2").Value = True
    Sheet1.Range("A3").Value = "b"
    Sheet1.Range("A4").Value = 7
    Sheet1.Range("A5").Value = 3
    Sheet1.Range("C1").Value = "a": Sheet1.Range("C2").Value = "b": Sheet1.Range("C3").Value = "c": Sheet1.Range("C4").Value = "d"
    Sheet1.Range("D1").Value = 1: Sheet1.Range("D2").Value = 2: Sheet1.Range("D3").Value = 3: Sheet1.Range("D4").Value = 4
    Application.EnableEvents = True
End Sub

Private Sub Cells_()
    Dim i As Long, s As String
    For i = 1 To 5
        s = s & " " & TypeName(Sheet1.Cells(i, 1).Value) & ":" & Sheet1.Cells(i, 1).Text
    Next
    L "cells" & s
End Sub

Private Sub Controls_()
    With Bound
        L "controls", .T1.Text, .K1.Value, .L1.ListIndex, .S1.Value, .D1.Text, .D1.Value
    End With
End Sub

Public Function FromTheSheet() As String
    Fill
    Load Bound
    Controls_
    L "cell changes"
    Sheet1.Range("A1").Value = 99
    Controls_
    Sheet1.Range("A2").Value = 0
    Sheet1.Range("A3").Value = "d"
    Sheet1.Range("A4").Value = 50
    Sheet1.Range("A5").Value = 1
    Controls_
    Sheet1.Range("C4").Value = "new"
    Controls_
    Shut
    FromTheSheet = Logged()
End Function

Public Function ToTheSheet() As String
    Fill
    Load Bound
    L "changed by code"
    Bound.T1.Text = "text"
    Bound.K1.Value = False
    Bound.L1.ListIndex = 2
    Bound.S1.Value = 9
    Bound.D1.ListIndex = 0
    Cells_
    Unload Bound
    L "unloaded"
    Cells_
    ToTheSheet = Logged()
End Function

Public Function ByKeys() As String
    Fill
    Bound.L1.ControlSource = ""
    Bound.Show vbModeless
    DoEvents
    Bound.L1.ControlSource = "Sheet1!A3"
    L "typed"
    Hands.Types "3,5"
    Cells_
    Hands.Keys "Tab"
    Cells_
    L "space"
    Hands.Keys "Space"
    Cells_
    Hands.Keys "Tab"
    Cells_
    Hands.Keys "Down"
    Cells_
    Hands.Keys "Tab"
    Cells_
    Bound.T1.SetFocus
    Hands.Keys "+Home Del"
    L "emptied"
    Bound.T2.SetFocus
    Cells_
    Shut
    ByKeys = Logged()
End Function

Public Function Later() As String
    Fill
    Load Bound
    On Error Resume Next
    Bound.T2.ControlSource = "Sheet1!A1": Er "source": L Bound.T2.Text, Bound.T2.ControlSource
    Bound.T2.ControlSource = "": Er "none": L Bound.T2.Text
    Bound.T2.ControlSource = "nowhere!A1": Er "nowhere"
    Bound.T2.ControlSource = "Sheet1!A1:A2": Er "two cells": L Bound.T2.Text
    ThisWorkbook.Names.Add "OneCell", "=Sheet1!$D$2"
    Bound.T2.ControlSource = "OneCell": Er "a name": L Bound.T2.Text, Bound.T2.ControlSource
    Bound.T2.ControlSource = "D3": Er "no sheet": L Bound.T2.Text
    Sheet1.Range("D3").Formula = "=1+1": L Bound.T2.Text
    Bound.T2.Text = "9": L Sheet1.Range("D3").Formula
    Shut
    Later = Logged()
End Function
