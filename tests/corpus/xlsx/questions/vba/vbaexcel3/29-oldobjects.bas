' Members of objects of old and of sheets with dialogs, cells that are run, names in brackets behind objects, and the looks new shapes begin with.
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

Private Sub Pts(v)
    Dim i, s
    For i = 1 To UBound(v, 1)
        s = s & " (" & Round(v(i, 1), 2) & "|" & Round(v(i, 2), 2) & ")"
    Next
    said = said & Mid(s, 2) & vbLf
End Sub

Public Function Drawn() As String
    Dim ws As Object, a As Object, d As Object, x, k
    On Error Resume Next

    Set ws = Workbooks.Add.Worksheets(1)
    Set a = ws.Arcs.Add(10, 20, 110, 70): W a, a.Left, a.Top, a.Width, a.Height, a.Name, ws.Arcs.Count: E "arc"
    Set a = ws.Arcs.Add(110, 70, 10, 20): W a.Left, a.Top, a.Width, a.Height: E "arc back"
    W ws.Shapes(1).AutoShapeType, ws.Shapes(1).Adjustments.Count, ws.Shapes(1).Adjustments(1), ws.Shapes(1).Adjustments(2), ws.Shapes(1).Fill.Visible, ws.Shapes(1).ShapeStyle: E "arc shape"
    Set d = ws.Drawings.Add(10, 100, 60, 150, False): W d, d.Left, d.Top, d.Width, d.Height, ws.Drawings.Count: E "drawing": Pts d.Vertices: E "vertices"
    d.AddVertex 100, 100: Pts d.Vertices: E "added": d.AddVertex 120, 160: Pts d.Vertices: E "added": W d.Left, d.Top, d.Width, d.Height: E "place"
    d.Reshape 2, True, 70, 120: Pts d.Vertices: E "inserted": d.Reshape 1, False, 5, 95: Pts d.Vertices: E "moved": d.Reshape 1, False: Pts d.Vertices: E "without": d.Reshape 9, False, 5, 5: Pts d.Vertices: E "beyond"
    Set d = ws.Drawings.Add(200, 100, 260, 150, True): d.AddVertex 300, 90: Pts d.Vertices: E "closed": W ws.Shapes(ws.Shapes.Count).Fill.Visible, ws.Shapes(ws.Shapes.Count).Type: E "closed shape"
    For Each k In Array("Arcs", "Drawings", "Rectangles", "Ovals", "TextBoxes", "Buttons")
        If ws.Rectangles.Count = 0 Then ws.Rectangles.Add 10, 200, 20, 20: ws.Ovals.Add 40, 200, 20, 20: ws.TextBoxes.Add 70, 200, 20, 20: ws.Buttons.Add 100, 200, 20, 20
        x = Empty: x = CallByName(ws, k, VbMethod).AutoScaleFont: W k, x: E "AutoScaleFont"
        CallByName(ws, k, VbMethod)(1).AutoScaleFont = True: x = Empty: x = CallByName(ws, k, VbMethod)(1).AutoScaleFont: W x: E "set"
    Next
    ws.DrawingObjects.Reshape 1, True, 5, 5: E "all reshape": x = Empty: x = ws.DrawingObjects.Vertices: Pts x: E "all vertices"
    ws.Parent.Close False
    Drawn = Told()
End Function

Public Function Rest() As String
    Dim wb As Workbook, ws As Object, c As Object, o As Object, p As Object, x, i
    On Error Resume Next

    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set c = ws.Shapes.AddFormControl(1, 10, 10, 80, 20).ControlFormat: c.Value = 1: x = c: W x: E "default": c = -4146: W c.Value: E "set default": c.[_Default] = 1: W c.[_Default], c.Value: E "named"
    Set c = ws.Shapes.AddChart2(201, 51, 10, 50, 200, 150).Chart: W c.OLEObjects.Count: E "embedded": W c.Buttons.Count: E "buttons": W c.Hyperlinks, c.Hyperlinks.Count: E "links"
    Set c = wb.Charts.Add: W c.OLEObjects, c.OLEObjects.Count: E "sheet": W c.Buttons, c.Buttons.Count: E "buttons": W c.Hyperlinks, c.Hyperlinks.Count: E "links": Set o = c.Buttons.Add(10, 10, 50, 20): W o, o.Name, c.Buttons.Count, c.Shapes.Count: E "added"
    ws.Activate
    W wb.ActiveSlicer: E "slicer"
    For i = 1 To 6: ws.Cells(i, 1).Value = Array("City", "Aix", "Bonn", "Aix", "Cork", "Bonn")(i - 1): ws.Cells(i, 2).Value = IIf(i = 1, "Sales", i): Next
    wb.PivotTableWizard 1, ws.Range("A1:B6"), ws.Range("E3"), "Wiz": E "wizard": W ws.PivotTables.Count, ws.PivotTables(1).Name, ws.PivotTables(1).Version: E "table"
    Set p = wb.SlicerCaches.Add2(ws.PivotTables(1), "City").Slicers.Add(ws, , "Box", "Box", 100, 300, 100, 120): W p, p.Name: E "slicer": p.Shape.Select: W Selection, wb.ActiveSlicer, wb.ActiveSlicer.Name: E "selected": ws.Range("A1").Select: W wb.ActiveSlicer: E "cells"
    W ws.DisplayAutomaticPageBreaks, ws.DisplayPageBreaks: ws.DisplayAutomaticPageBreaks = True: W ws.DisplayAutomaticPageBreaks, ws.DisplayPageBreaks: ws.DisplayPageBreaks = False: W ws.DisplayAutomaticPageBreaks: E "breaks"
    ws.Range("A1:B6").AutoFilter: W ws.[_AutoFilter], ws.[_AutoFilter].Range.Address: E "filter": W ws.[_Sort]: E "filter"
    Set o = ws.Shapes.Range(Array(1, 2)).Group: Set o = ws.GroupObjects(1): W o: o.CheckSpelling: E "spelling": W ws.DrawingObjects.InputType: E "input": W ws.DrawingObjects.Accelerator: E "accelerator": W ws.DrawingObjects.MultiLine: E "lines"
    W ws.DrawingObjects.LinkCombo: E "combo": W ws.DrawingObjects.DefaultButton: E "button": W ws.DrawingObjects.HelpButton: E "help": W ws.DrawingObjects.CancelButton: E "cancel": W ws.DrawingObjects.DismissButton: E "dismiss": W ws.DrawingObjects.DisplayVerticalScrollBar: E "scroll"
    wb.Close False
    Rest = Told()
End Function

Public Function OfDialogs() As String
    Dim wb As Workbook, d As Object, n
    On Error Resume Next
    Set wb = Workbooks.Add
    Set d = wb.DialogSheets.Add
    For Each n In Array("EnableCalculation", "ChartObjects", "DisplayAutomaticPageBreaks", "EnableAutoFilter", "EnableOutlining", "EnablePivotTable", "Names", "HPageBreaks", "VPageBreaks", "QueryTables", "DisplayPageBreaks", _
        "Comments", "Hyperlinks", "_DisplayRightToLeft", "_AutoFilter", "DisplayRightToLeft", "CustomProperties", "SmartTags", "Protection", "EnableFormatConditionsCalculation", "_Sort", "CommentsThreaded", "AutoFilter", _
        "Sort", "NamedSheetViews", "EnableSelection", "ScrollArea", "StandardWidth", "UsedRange", "PivotTables", "Scenarios", "Outline", "ListObjects", "Cells", "PrintedCommentPages", "Index", "Type")
        G d, CStr(n)
    Next
    For Each n In Array("EnableCalculation", "DisplayAutomaticPageBreaks", "EnableAutoFilter", "EnableOutlining", "EnablePivotTable", "DisplayPageBreaks", "DisplayRightToLeft", "EnableFormatConditionsCalculation")
        L d, CStr(n), True
        L d, CStr(n), False
    Next
    L d, "_DisplayRightToLeft", 1
    M d, "ResetAllPageBreaks": M d, "ClearCircles": M d, "CircleInvalid": M d, "_CheckSpelling"
    W d.OLEObjects, d.OLEObjects.Count: E "embedded"
    Set n = d.ChartObjects.Add(10, 10, 100, 100): E "chart": W d.ChartObjects.Count: E "charts"
    wb.Close False
    OfDialogs = Told()
End Function

Public Function OfTimesPast() As String
    Dim wb As Workbook, ws As Worksheet, o As Object, n
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    G ws, "SmartTags": G ws.Range("A1"), "SmartTags": W ws.Range("A1").SoundNote: E "sound"
    Set o = ws.Range("A1").SmartTags: G o, "Count": W o.Parent: E "parent"
    Set o = ws.Range("A1").SmartTags.Add("urn:schemas-microsoft-com:office:smarttags#stockticker"): W o: E "add": W ws.SmartTags.Count: E "after"
    For Each n In Array("SmartTagOptions", "ServerViewableItems", "HTMLProject", "DocumentLibraryVersions", "ContentTypeProperties", "ServerPolicy", "SharedWorkspace")
        G wb, CStr(n)
    Next
    G Application, "FileSearch": G Application, "FileFind"
    Set o = ws.Range("A1").SoundNote: W o.Parent: E "parent": o.Delete: E "delete": o.Play: E "play"
    wb.Close False
    OfTimesPast = Told()
End Function

Public Function RunCells() As String
    Dim wb As Workbook, ms As Object, ws As Worksheet, v, o As Object
    On Error Resume Next
    Set wb = Workbooks.Add: Set ws = wb.Worksheets(1)
    Set ms = wb.Sheets.Add(, , , 3)
    ms.Range("A1").Formula = "=RESULT(1)": ms.Range("A2").Formula = "=ARGUMENT(""x"")": ms.Range("A3").Formula = "=RETURN(x*2)"
    ms.Range("B1").Formula = "=RETURN(12)"
    E "make"
    v = Empty: v = ms.Range("A1").Run(4): W v: E "cell"
    v = Empty: v = ms.Range("B1").Run: W v: E "cell without"
    v = Empty: v = ms.Range("B1:B2").Run: W v: E "two cells"
    v = Empty: v = Application.Run(ms.Range("A1"), 4): W v: E "application"
    v = Empty: v = ws.Range("A1").Run: W v: E "empty cell"
    v = Empty: v = Application.Run(ws.Range("A1")): W v: E "application, empty cell"
    ws.Range("C1").Value = "RunCells"
    v = Empty: v = Application.Run(ws.Range("C1")): W v: E "application, name in a cell"
    v = Empty: v = Application.Run(5): W v: E "number"
    Set o = wb.PivotTables: W o: E "tables": W o.Parent: E "parent"
    wb.Close False
    RunCells = Told()
End Function

Public Function InBrackets() As String
    Dim ws As Worksheet, o As Object, v As Variant, c As New Collection, r As Range
    On Error Resume Next
    Set ws = Workbooks.Add.Worksheets(1): ws.Range("A1").Value = 7
    Set o = c: o.[Add] 5: said = said & " add " & Err.Number & " " & c.Count: Err.Clear
    said = said & " count " & TypeName(o.[Count]) & Err.Number: Err.Clear
    Set o = ws.Range("A1"): said = said & " value " & TypeName(o.[Value]) & Err.Number: Err.Clear
    said = said & " address " & TypeName(o.[Address]) & Err.Number: Err.Clear
    Set v = ws.Range("A1"): said = said & " value " & TypeName(v.[Value]) & Err.Number: Err.Clear
    Set r = v: said = said & " value " & TypeName(r.[Value]) & Err.Number: Err.Clear
    Set o = ws: said = said & vbLf & " name " & TypeName(o.[Name]) & Err.Number: Err.Clear
    said = said & " range " & TypeName(o.[Range]) & Err.Number: Err.Clear
    said = said & " a1 " & TypeName(o.[A1]) & Err.Number: Err.Clear
    said = said & " a1 " & CStr(o.[A1]) & " " & Err.Number: Err.Clear
    o.[A2] = 9: said = said & " set " & ws.Range("A2").Value & " " & Err.Number: Err.Clear
    o.[Name] = "New": said = said & " set name " & ws.Name & " " & Err.Number: Err.Clear
    o.[Calculate]: said = said & " calculate " & Err.Number: Err.Clear
    said = said & " early " & TypeName(ws.[Name]) & Err.Number: Err.Clear
    Set o = ws.Parent: said = said & vbLf & " book " & TypeName(o.[Name]) & Err.Number: Err.Clear
    Set o = Application: said = said & " app " & TypeName(o.[Name]) & Err.Number & " " & TypeName(o.[A1]) & Err.Number: Err.Clear
    Set o = CreateObject("Scripting.Dictionary"): said = said & " dictionary " & TypeName(o.[Count]) & Err.Number: Err.Clear
    ws.Parent.Close False
    InBrackets = Told()
End Function

Public Function Defaults() As String
    Dim ws As Worksheet, c As Object, d As ControlFormat
    On Error Resume Next
    Set ws = Workbooks.Add.Worksheets(1)
    Set c = ws.Shapes.AddFormControl(1, 10, 10, 80, 20).ControlFormat: Set d = c
    d.[_Default] = 1: said = said & " early " & Err.Number & " " & d.Value: Err.Clear
    c.[_Default] = 0: said = said & " late " & Err.Number & " " & d.Value: Err.Clear
    c.Value = 1: said = said & " value " & Err.Number & " " & d.Value: Err.Clear
    CallByName c, "_Default", VbLet, -4146: said = said & " named " & Err.Number & " " & d.Value: Err.Clear
    said = said & " " & c.[_Default] & " " & Err.Number: Err.Clear
    said = said & " " & d.[_Default] & " " & Err.Number: Err.Clear
    Dim o As Object: Set o = ws
    said = said & " " & TypeName(o.[_AutoFilter]) & " " & Err.Number: Err.Clear
    said = said & " " & TypeName(o.[_Sort]) & " " & Err.Number: Err.Clear
    said = said & " " & TypeName(ws.[_AutoFilter]) & " " & Err.Number: Err.Clear
    said = said & " " & TypeName(ws.[_Sort]) & " " & Err.Number: Err.Clear
    ws.Parent.Close False
    Defaults = Told()
End Function

Public Function Looks() As String
    Dim ws As Worksheet, k, s As Shape, t As String, u As String
    On Error Resume Next
    Set ws = Workbooks.Add.Worksheets(1)
    For k = 1 To 183
        Set s = Nothing: Err.Clear
        Set s = ws.Shapes.AddShape(k, 10, 10, 50, 40)
        If s Is Nothing Then
            u = "E" & Err.Number
        Else
            u = s.Fill.Visible & " " & s.ShapeStyle & " " & s.Line.ForeColor.ObjectThemeColor & " " & s.Line.ForeColor.Brightness & " " & s.TextFrame2.VerticalAnchor & " " & s.TextFrame2.TextRange.ParagraphFormat.Alignment & " " & s.TextFrame2.TextRange.Font.Fill.ForeColor.ObjectThemeColor
            s.Delete
        End If
        If u <> t Then Looks = Looks & vbLf & k & ": " & u: t = u
    Next
    ws.Parent.Close False
End Function
