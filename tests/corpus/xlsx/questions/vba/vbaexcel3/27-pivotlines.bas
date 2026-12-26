' The lines of pivot tables, what is grouped, drilled into and sorted by a line, where captions stand, texts for empty values and the names of styles.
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

Private Function Made(wb As Workbook, Optional twoData As Boolean = True) As PivotTable
    Dim ws As Worksheet, i, p As PivotTable
    Set ws = wb.Worksheets(1)
    ws.Range("A1:E1").Value = Array("Region", "City", "Year", "Sales", "Cost")
    For i = 0 To 11
        ws.Range("A2:E2").Offset(i).Value = Array(Array("North", "South")(i Mod 2), Array("Aix", "Bonn", "Cork", "Derry")(i Mod 4), Array(2020, 2021)((i \ 4) Mod 2), i + 1, (i + 1) * 2)
    Next
    Set p = wb.PivotCaches.Create(1, ws.Range("A1:E13")).CreatePivotTable(ws.Range("H3"), "P1")
    p.AddFields Array("Region", "City"), "Year"
    p.AddDataField p.PivotFields("Sales"), "Sum S", -4157
    If twoData Then p.AddDataField p.PivotFields("Cost"), "Max C", -4136
    Set Made = p
End Function

Private Function Line(ByVal l As Object) As String
    Dim c, s
    s = l.Position & ":" & l.LineType & "["
    For Each c In l.PivotLineCells
        s = s & c.PivotCellType & " " & c.Range.Address(0, 0) & "; "
    Next
    s = s & "] full " & l.PivotLineCells.Full & " " & l.PivotLineCellsFull.Count & "["
    For Each c In l.PivotLineCellsFull
        s = s & c.PivotCellType & " " & c.Range.Address(0, 0) & "; "
    Next
    Line = s & "]"
End Function

Private Sub Lines(p As PivotTable)
    Dim l
    W p.TableRange1.Address(0, 0), p.PivotRowAxis.PivotLines.Count, p.PivotColumnAxis.PivotLines.Count
    For Each l In p.PivotRowAxis.PivotLines: said = said & " r " & Line(l) & vbLf: Next
    E "rows"
    For Each l In p.PivotColumnAxis.PivotLines: said = said & " c " & Line(l) & vbLf: Next
    E "columns"
End Sub

Public Function Lines_() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Set p = Made(wb): Lines p
    p.RowAxisLayout 1: Lines p
    wb.Close False
    Lines_ = Told()
End Function

Public Function Subtotals_() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Set p = Made(wb, False): p.RowAxisLayout 1: p.ColumnGrand = False: p.PivotFields("City").LayoutBlankLine = False: p.PivotFields("Region").LayoutBlankLine = True: Lines p
    p.PivotFields("Region").Subtotals(1) = False: p.PivotFields("Region").Subtotals(3) = True: p.PivotFields("Region").Subtotals(4) = True: E "subs": Lines p
    wb.Close False
    Subtotals_ = Told()
End Function

Public Function Parents_() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Set p = Made(wb, False): p.PivotFields("Year").Orientation = 0: E "hid": Lines p
    p.PivotFields("Region").PivotItems("North").ShowDetail = False: Lines p
    W TypeName(p.PivotRowAxis.Parent), TypeName(p.PivotRowAxis.PivotLines.Parent), TypeName(p.PivotRowAxis.PivotLines(1).Parent), TypeName(p.PivotRowAxis.PivotLines(1).PivotLineCells.Parent): E "parents"
    W TypeName(p.PivotRowAxis.PivotLines.Item(9)): E "beyond": W TypeName(p.PivotRowAxis.PivotLines.Item(0)): E "zero": W TypeName(p.PivotRowAxis.PivotLines(1).PivotLineCells(5)): E "cell beyond"
    wb.Close False
    Parents_ = Told()
End Function

Public Function Three() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Set p = Made(wb, False): p.PivotFields("Year").Orientation = 1: p.PivotFields("Region").Orientation = 1: p.PivotFields("City").Orientation = 1
    wb.Worksheets(1).Range("A14:E14").Value = Array("North", "Bonn", 2020, 5, 6)
    p.RowAxisLayout 1: Lines p
    p.PivotFields("Year").PivotItems(1).ShowDetail = False: p.PivotFields("City").Orientation = 0: Lines p
    wb.Close False
    Three = Told()
End Function

Public Function Outline() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Set p = Made(wb, False): p.PivotFields("Year").Orientation = 1: p.PivotFields("Region").Orientation = 1: p.PivotFields("City").Orientation = 1
    p.RowAxisLayout 2: Lines p
    p.PivotFields("Year").LayoutForm = 0: p.PivotFields("Region").Orientation = 2: p.RowAxisLayout 0: Lines p
    wb.Close False
    Outline = Told()
End Function

Public Function Mixed() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Set p = Made(wb, True): p.DataPivotField.Orientation = 1: Lines p
    p.RowAxisLayout 1: Lines p
    p.PivotFields("City").Orientation = 2: Lines p
    wb.Close False
    Mixed = Told()
End Function

Public Function Custom() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Dim c As PivotCell
    Set p = Made(wb, False): p.RowAxisLayout 1: p.PivotFields("Region").Subtotals(1) = False: p.PivotFields("Region").Subtotals(3) = True: p.PivotFields("Region").Subtotals(4) = True
    For Each v In Array("H7", "J7", "J8", "I7", "L8", "J13", "L13", "J5", "H3", "J3")
        Set c = Nothing: Set c = wb.Worksheets(1).Range(v).PivotCell: E CStr(v)
        W v, c.PivotCellType: W c.CustomSubtotalFunction: E " csf": W c.PivotRowLine.Position: E " rl": W c.PivotColumnLine.Position: E " cl"
    Next
    wb.Close False
    Custom = Told()
End Function

Public Function SortedByLine() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Dim f As PivotField, i
    Set p = Made(wb): p.RowAxisLayout 1: Set f = p.PivotFields("City")
    f.AutoSort 1, "Max C", p.PivotColumnAxis.PivotLines(2): E "s": W f.AutoSortField, f.AutoSortPivotLine.Position, f.AutoSortCustomSubtotal: E "p"
    f.AutoSort 1, "Max C", p.PivotColumnAxis.PivotLines(1): E "other field's line": W f.AutoSortField, f.AutoSortPivotLine.Position: E "p"
    p.PivotFields("Year").AutoSort 2, "Sum S", p.PivotRowAxis.PivotLines(2): E "year by row line": W p.PivotFields("Year").AutoSortField, p.PivotFields("Year").AutoSortPivotLine.Position: E "p"
    p.PivotFields("Year").AutoSort 2, "Sum S", p.PivotColumnAxis.PivotLines(2): E "year by column line"
    p.PivotFields("Region").AutoSort 2, "Sum S", 3: E "number": W p.PivotFields("Region").AutoSortPivotLine.Position: E "p"
    p.PivotFields("Region").AutoSort 2, "Sum S", , 2: E "custom": W p.PivotFields("Region").AutoSortPivotLine.Position, p.PivotFields("Region").AutoSortCustomSubtotal: E "p"
    For i = 6 To 12: said = said & wb.Worksheets(1).Cells(i, 8).Value & "/" & wb.Worksheets(1).Cells(i, 9).Value & "; ": Next
    wb.Close False
    SortedByLine = Told()
End Function

Public Function Grouped() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Dim f As PivotField, i As PivotItem
    Set p = Made(wb, False): p.PivotFields("Region").Orientation = 0
    wb.Worksheets(1).Range("H5:H6").Select: E "sel": wb.Worksheets(1).Range("H5:H6").Group: E "group"
    For Each f In p.PivotFields
        W f.Name, f.Orientation, f.TotalLevels: E "f": W TypeName(f.ParentField), f.ParentField.Name: E " pf": W TypeName(f.ChildField), f.ChildField.Name: E " cf"
        If f.Orientation = 1 Then
            For Each i In f.PivotItems
                W i.Name, TypeName(i.ParentItem), i.ParentItem.Name: E " pi": W i.ParentShowDetail: E " psd": W i.ChildItems.Count: E " ci"
            Next
        End If
    Next
    W p.PivotFields("City").DrillTo: E "drillto": p.PivotFields("City").DrillTo "City2": E "dt"
    wb.Close False
    Grouped = Told()
End Function

Public Function Drilled() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Dim f, g
    Set p = Made(wb, False): p.PivotFields("Region").Orientation = 0
    wb.Worksheets(1).Range("H5:H6").Select: wb.Worksheets(1).Range("H5:H6").Group: W "grouped", p.TableRange1.Address(0, 0)
    For Each f In Array("City", "City2")
        For Each g In Array("City2", "City", "City2", "City2")
            p.PivotFields(f).DrillTo CStr(g): E "dt": W f, g, p.TableRange1.Address(0, 0), p.PivotFields("City2").PivotItems(1).ShowDetail, p.PivotFields("City2").PivotItems(2).ShowDetail, p.PivotFields("City2").TotalLevels, p.PivotFields("City").TotalLevels: E "x"
        Next
    Next
    p.PivotFields("Region").Orientation = 1: W p.PivotFields("Region").Position, p.PivotFields("City2").Position, p.TableRange1.Address(0, 0)
    p.PivotFields("City").DrillTo "City2": W p.TableRange1.Address(0, 0), p.PivotFields("Region").PivotItems(1).ShowDetail: p.PivotFields("City2").DrillTo "City": W p.TableRange1.Address(0, 0): E "r"
    p.PivotFields("Region").Position = 1: W p.TableRange1.Address(0, 0): p.PivotFields("City").DrillTo "City2": W p.TableRange1.Address(0, 0), p.PivotFields("Region").PivotItems(1).ShowDetail: p.PivotFields("City2").DrillTo "City": W p.TableRange1.Address(0, 0): E "r"
    wb.Close False
    Drilled = Told()
End Function

Public Function DefaultLayout() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Dim t2
    Set p = Made(wb, True): p.RowAxisLayout 1: p.TableStyle2 = "PivotStyleMedium3": p.PivotFields("Region").Subtotals(1) = False: p.PivotFields("Region").Subtotals(4) = True: p.SubtotalLocation 2: p.PivotFields("Year").Subtotals(1) = False: p.MergeLabels = True: p.PrintTitles = True: p.RepeatItemsOnEachPrintedPage = False: p.CompactRowIndent = 4: p.ShowDrillIndicators = False: p.DisplayFieldCaptions = False: p.PreserveFormatting = False: p.ErrorString = "e": p.DisplayErrorString = True: p.ShowValuesRow = True: p.PageFieldOrder = 2
    For t2 = 1 To 2
        W p.TableStyle2.Name, p.PivotFields("Region").Subtotals(1), p.PivotFields("Region").Subtotals(4), p.PivotFields("Region").LayoutSubtotalLocation, p.PivotFields("Year").Subtotals(1), p.PivotFields("City").Subtotals(1), p.MergeLabels, p.PrintTitles, p.RepeatItemsOnEachPrintedPage, p.CompactRowIndent
        W p.ShowDrillIndicators, p.DisplayFieldCaptions, p.PreserveFormatting, p.ErrorString, p.DisplayErrorString, p.ShowValuesRow, p.PageFieldOrder, p.PivotFields("Sales").LayoutForm, p.PivotFields("Year").LayoutForm, p.PivotFields("Year").LayoutCompactRow, p.TableRange1.Address(0, 0): E "x"
        If t2 = 1 Then p.ApplyLayout: E "al"
    Next
    wb.Close False
    DefaultLayout = Told()
End Function

Public Function DefaultLayout2() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Set p = Made(wb, False): p.RowAxisLayout 1: p.RowGrand = False: p.ColumnGrand = False: p.TableStyle2 = "PivotStyleMedium3": p.PivotFields("Region").Subtotals(1) = False: p.RepeatAllLabels 2: p.HasAutoFormat = False: p.ShowTableStyleRowStripes = True: p.InGridDropZones = True: p.NullString = "x": p.PivotFields("Region").LayoutBlankLine = True
    W p.RowGrand, p.ColumnGrand, p.TableStyle2, p.PivotFields("Region").Subtotals(1), p.PivotFields("Region").LayoutForm, p.PivotFields("Region").RepeatLabels, p.HasAutoFormat, p.ShowTableStyleRowStripes, p.InGridDropZones, p.NullString, p.PivotFields("Region").LayoutBlankLine, p.PivotFields("Region").LayoutCompactRow
    p.ApplyLayout: E "al"
    W p.RowGrand, p.ColumnGrand, p.TableStyle2, p.PivotFields("Region").Subtotals(1), p.PivotFields("Region").LayoutForm, p.PivotFields("Region").RepeatLabels, p.HasAutoFormat, p.ShowTableStyleRowStripes, p.InGridDropZones, p.NullString, p.PivotFields("Region").LayoutBlankLine, p.PivotFields("Region").LayoutCompactRow
    wb.Close False
    DefaultLayout2 = Told()
End Function

Public Function Captions() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Dim k, f, v2
    For Each k In Array(1, 0, 2)
        For Each f In Array(True, False)
            For Each v2 In Array(True, False)
                Set p = Made(wb, CBool(f)): p.RowAxisLayout CLng(k): W k, f, v2, p.TableRange1.Address(0, 0)
                p.DisplayFieldCaptions = False: W "nocap", p.TableRange1.Address(0, 0)
                If v2 Then p.ShowValuesRow = True: W "values row", p.TableRange1.Address(0, 0)
                p.DisplayFieldCaptions = True: W "cap", p.TableRange1.Address(0, 0)
                p.InGridDropZones = True: W "classic", p.TableRange1.Address(0, 0): p.DisplayFieldCaptions = False: W "classic nocap", p.TableRange1.Address(0, 0)
                p.TableRange2.Clear
            Next
        Next
    Next
    wb.Close False
    Captions = Told()
End Function

Public Function CaptionsAcross() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Dim ws As Worksheet, n, k, q As PivotTable
    Set p = Made(wb): Set ws = wb.Worksheets(1)
    For n = 1 To 9
        Set ws = wb.Worksheets.Add(, wb.Worksheets(wb.Worksheets.Count)): ws.Name = "N" & n: Set q = p.PivotCache.CreatePivotTable(ws.Range("B3"), "T" & n)
        Select Case n
            Case 1: q.AddFields Array("Region"), "Year": q.AddDataField q.PivotFields("Sales"), "Sum S", -4157: q.AddDataField q.PivotFields("Cost"), "Max C", -4136
            Case 2: q.AddFields Array("Region"), "Year": q.AddDataField q.PivotFields("Sales"), "Sum S", -4157: q.AddDataField q.PivotFields("Cost"), "Max C", -4136: q.DataPivotField.Orientation = 1
            Case 3: q.AddFields Array("Region"), Array("Year", "City"): q.AddDataField q.PivotFields("Sales"), "Sum S", -4157: q.AddDataField q.PivotFields("Cost"), "Max C", -4136
            Case 4: q.AddFields Array("Region"), "Year"
            Case 5: q.AddFields Array("Region"): q.AddDataField q.PivotFields("Sales"), "Sum S", -4157: q.AddDataField q.PivotFields("Cost"), "Max C", -4136
            Case 6: q.AddFields , "Year": q.AddDataField q.PivotFields("Sales"), "Sum S", -4157: q.AddDataField q.PivotFields("Cost"), "Max C", -4136
            Case 7: q.AddFields Array("Region"), "Year": q.AddDataField q.PivotFields("Sales"), "Sum S", -4157
            Case 8: q.AddFields , "Year": q.AddDataField q.PivotFields("Sales"), "Sum S", -4157
            Case 9: q.AddFields Array("Region"), "Year": q.AddDataField q.PivotFields("Sales"), "Sum S", -4157: q.AddDataField q.PivotFields("Cost"), "Max C", -4136: q.DataPivotField.Position = 1
        End Select
        E "made": W n, q.TableRange1.Address(0, 0): q.DisplayFieldCaptions = False: W q.TableRange1.Address(0, 0), ws.Range("B3").Text, ws.Range("C3").Text, ws.Range("B4").Text, ws.Range("C4").Text: q.RowAxisLayout 1: W q.TableRange1.Address(0, 0): q.InGridDropZones = True: W q.TableRange1.Address(0, 0): q.InGridDropZones = False: W q.TableRange1.Address(0, 0): E "n"
    Next
    wb.Close False
    CaptionsAcross = Told()
End Function

Public Function NullTexts() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Dim i, c, n, w1
    Set p = Made(wb): p.PivotFields("Max C").Orientation = 0: p.PivotFields("City").ShowAllItems = True: Set w1 = wb.Worksheets(1)
    p.PivotFields("Region").Orientation = 1: W p.TableRange1.Address
    For Each n In Array("x", "-", "0", "5", "n/a", "1,5", "1.5", "WAHR", "#NV", "- ", " -", "--", "", "12%", "a-b", "=1", "1.1.2020")
        p.NullString = n: E "null": W n, w1.Range("I7").Value, w1.Range("I7").Text, w1.Range("I7").NumberFormat, w1.Range("I7").PrefixCharacter: E "cell"
    Next
    p.NullString = "x": p.DisplayNullString = False: W w1.Range("I7").Value, w1.Range("I7").Text: E "dn": p.DisplayNullString = True: W w1.Range("I7").Value, p.NullString: E "again"
    p.PivotFields("Sum S").NumberFormat = "0.00": W w1.Range("I7").Value, w1.Range("I7").Text: p.NullString = "": W w1.Range("I7").Value, w1.Range("I7").Text: E "f"
    p.DisplayNullString = False: W w1.Range("I7").Value, w1.Range("I7").Text: E "dnf"
    wb.Close False
    NullTexts = Told()
End Function

Public Function StyleNames() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Dim s, lo As ListObject
    Set p = Made(wb)
    W TypeName(p.TableStyle2), TypeName(p.TableStyle): E "at first": W p.TableStyle2.Name: E "name"
    p.TableStyle2 = "": E "none": W TypeName(p.TableStyle2): E "none": W p.TableStyle2: E "none v"
    p.TableStyle2 = "PivotStyleDark2": W p.TableStyle2, p.TableStyle, p.TableStyle2.Name: E "dark"
    p.TableStyle2 = "nothing": E "unknown": W p.TableStyle2: E "u"
    Set s = p.TableStyle2: E "set": W TypeName(s), s.Name, s.BuiltIn, s.ShowAsAvailablePivotTableStyle: E "s"
    p.TableStyle2 = s: E "given": p.TableStyle2 = wb.TableStyles("PivotStyleLight3"): E "object": W p.TableStyle2.Name: E "o"
    Set lo = wb.Worksheets(1).ListObjects.Add(1, wb.Worksheets(1).Range("A1:E13"), , 1): W TypeName(lo.TableStyle): E "lo": W lo.TableStyle, lo.TableStyle.Name: E "lon"
    lo.TableStyle = "": W TypeName(lo.TableStyle): E "lo none": W lo.TableStyle: E "lo v": lo.TableStyle = "TableStyleDark1": W lo.TableStyle.Name: E "lo dark"
    lo.TableStyle = wb.TableStyles("TableStyleLight3"): E "lo object": W lo.TableStyle.Name: E "lo o": lo.TableStyle = "nothing": E "lo unknown": W lo.TableStyle.Name: E "lo u"
    wb.Close False
    StyleNames = Told()
End Function
