' Styles of slicers and timelines: their parts and the formats of these, copies of them, and what is offered for which kind of object.
Option Explicit

Private said As String

' What was said since the last time.
Private Function Told() As String
    Told = said
    said = ""
End Function

Private Sub W(ParamArray a())
    Dim i, s
    For i = LBound(a) To UBound(a)
        If IsObject(a(i)) Then
            s = s & " <" & TypeName(a(i)) & ">"
        ElseIf IsArray(a(i)) Then
            s = s & " array"
        ElseIf IsError(a(i)) Then
            s = s & " " & CStr(a(i))
        ElseIf IsEmpty(a(i)) Then
            s = s & " empty"
        ElseIf VarType(a(i)) = vbDouble Then
            s = s & " D" & Round(a(i), 2)
        ElseIf VarType(a(i)) = vbBoolean Then
            s = s & IIf(a(i), " yes", " no")
        Else
            s = s & " " & Left(TypeName(a(i)), 1) & CStr(a(i))
        End If
    Next
    said = said & Mid(s, 2) & vbLf
End Sub

Private Sub E(what As String)
    If Err.Number <> 0 Then said = said & what & " E" & Err.Number & vbLf
    Err.Clear
End Sub

Private Sub G(o As Object, n As String)
    Dim v, x As Object
    On Error Resume Next
    Err.Clear
    Set x = CallByName(o, n, VbGet)
    If Err.Number = 0 Then
        W n, x
        If Not x Is Nothing Then W x.Count
        Err.Clear
    Else
        Err.Clear
        v = CallByName(o, n, VbGet)
        If Err.Number <> 0 Then E n Else W n, v
    End If
End Sub

Private Sub L(o As Object, n As String, v)
    On Error Resume Next
    Err.Clear
    CallByName o, n, VbLet, v
    E "set " & n
    G o, n
End Sub

Private Sub M(o As Object, n As String)
    Dim v
    On Error Resume Next
    Err.Clear
    v = CallByName(o, n, VbMethod)
    If Err.Number <> 0 Then E n Else W n, v
End Sub

Private Sub Shows(s As Object, what)
    Dim t
    On Error Resume Next
    t = what & ": " & s.Name & " " & s.BuiltIn
    t = t & " table " & s.ShowAsAvailableTableStyle & " pivot " & s.ShowAsAvailablePivotTableStyle & " slicer " & s.ShowAsAvailableSlicerStyle & " timeline " & s.ShowAsAvailableTimelineStyle
    If Err.Number <> 0 Then t = t & " E" & Err.Number
    said = said & t & vbLf
    Err.Clear
End Sub

Private Function Ask(o As Object, n) As String
    Dim v
    On Error Resume Next
    v = CallByName(o, n, VbGet)
    If Err.Number <> 0 Then
        Ask = " E" & Err.Number
    ElseIf IsNull(v) Then
        Ask = " null"
    Else
        Ask = " " & v
    End If
End Function

Private Sub Part(s As Object, i)
    Dim t, e As Object
    On Error Resume Next
    Set e = s.TableStyleElements(i)
    If Err.Number <> 0 Then
        said = said & i & " E" & Err.Number & vbLf
        Exit Sub
    End If
    t = i & ":" & Ask(e, "HasFormat")
    If Not e.HasFormat Then
        said = said & t & vbLf
        Exit Sub
    End If
    t = t & " fill" & Ask(e.Interior, "Color")
    t = t & " font" & Ask(e.Font, "Bold") & Ask(e.Font, "Italic") & Ask(e.Font, "Color") & Ask(e.Font, "Size") & Ask(e.Font, "Name")
    t = t & " line" & IIf(i < 30, Ask(e.Borders(9), "LineStyle") & Ask(e.Borders(7), "LineStyle"), "") & Ask(e.Borders(9), "Color")
    said = said & t & vbLf
    Err.Clear
End Sub

Private Sub Has(s As Object, what)
    Dim i, t
    On Error Resume Next
    For i = 0 To s.TableStyleElements.Count - 1
        If s.TableStyleElements(i).HasFormat Then t = t & " " & i
    Next
    said = said & what & " " & s.TableStyleElements.Count & ":" & t & vbLf
End Sub

Public Function Styles() As String
    Dim wb As Workbook, s As Object, d As Object, n
    On Error Resume Next
    Set wb = Workbooks.Add: n = wb.TableStyles.Count
    Set s = wb.TableStyles("SlicerStyleLight1"): Shows s, "own": Has s, "own"
    Set s = wb.TableStyles("TimeSlicerStyleLight1"): Shows s, "timelines": Has s, "timelines"
    wb.TableStyles("SlicerStyleLight1").Delete: E "delete an own one"
    Set d = wb.TableStyles.Add("New"): Shows d, "new": Has d, "new"
    d.ShowAsAvailableSlicerStyle = True: E "new for slicers": Shows d, "new"
    d.ShowAsAvailableTimelineStyle = True: E "new for timelines": Shows d, "new"
    d.ShowAsAvailableTableStyle = True: E "new for tables": Shows d, "new"
    W wb.TableStyles.Count - n, wb.TableStyles("New").Name
    Set s = wb.TableStyles.Add("Mine"): s.ShowAsAvailableSlicerStyle = True
    s.ShowAsAvailableSlicerStyle = False: E "not for slicers": Shows s, "now"
    s.ShowAsAvailableTableStyle = True: E "for tables": Shows s, "now"
    s.ShowAsAvailableSlicerStyle = True: E "for slicers": Shows s, "now"
    Set d = wb.TableStyles.Add("Second"): d.ShowAsAvailableTimelineStyle = True: E "second for timelines": Shows d, "second"
    Set d = wb.TableStyles.Add("Third"): d.ShowAsAvailableTableStyle = True: d.ShowAsAvailableSlicerStyle = True: E "third for both": Shows d, "third"
    wb.DefaultSlicerStyle = "New": E "usual one": W wb.DefaultSlicerStyle.Name: wb.DefaultTimelineStyle = "Second": E "usual one of timelines": W wb.DefaultTimelineStyle.Name
    wb.Close False
    Styles = Told()
End Function

Public Function Parts() As String
    Dim wb As Workbook, s As Object, i
    On Error Resume Next
    Set wb = Workbooks.Add
    Set s = wb.TableStyles.Add("Mine"): s.ShowAsAvailableSlicerStyle = True
    With s.TableStyleElements(0): .Interior.Color = 65280: .Font.Size = 14: .Font.Name = "Arial": .Font.Bold = True: .Font.Color = 255: .Borders(9).LineStyle = 1: End With: E "whole"
    With s.TableStyleElements(1): .Interior.Color = 255: .Font.Size = 16: .Borders(9).LineStyle = 1: .Borders(9).Color = 16711680: End With: E "header"
    With s.TableStyleElements(28): .Interior.Color = 65535: .Font.Italic = True: .Borders.LineStyle = 1: End With: E "28"
    With s.TableStyleElements(30): .Interior.Pattern = 4000: .Interior.Gradient.Degree = 90: .Font.Bold = True: End With: E "30"
    Has s, "mine"
    For Each i In Array(0, 1, 2, 28, 29, 30)
        Part s, i
    Next
    s.TableStyleElements(28).Clear: E "clear": Part s, 28
    s.TableStyleElements(0).Clear: E "clear": Part s, 0
    Part wb.TableStyles("SlicerStyleLight1"), 28
    wb.TableStyles("SlicerStyleLight1").TableStyleElements(28).Interior.Color = 255: E "of an own one"
    Set s = wb.TableStyles("TableStyleMedium2").Duplicate("Table"): Has s, "table": Shows s, "table"
    wb.Close False
    Parts = Told()
End Function

Public Function Used() As String
    Dim wb As Workbook, ws As Object, c As Object, l As Object, s As Object
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    ws.Range("A1:B1").Value = Array("City", "Sum"): ws.Range("A2:B2").Value = Array("Aix", 1): ws.Range("A3:B3").Value = Array("Bonn", 2)
    Set l = ws.ListObjects.Add(1, ws.Range("A1:B3"), , 1)
    Set c = wb.SlicerCaches.Add2(l, "City").Slicers.Add(ws, , "S1", "City", 10, 200, 120, 100): E "slicer"
    W TypeName(c.Style), c.Style.Name
    Set s = wb.TableStyles.Add("Mine"): s.ShowAsAvailableSlicerStyle = True
    c.Style = "Mine": E "by name": W c.Style.Name
    c.Style = "SlicerStyleDark2": c.Style = s: E "by the style": W c.Style.Name
    Set s = wb.TableStyles.Add("None"): c.Style = "None": E "one of tables": W c.Style.Name
    s.ShowAsAvailableSlicerStyle = True: c.Style = "None": E "now of slicers": W c.Style.Name
    s.ShowAsAvailableSlicerStyle = False: E "no more": W c.Style.Name
    wb.Close False
    Used = Told()
End Function
