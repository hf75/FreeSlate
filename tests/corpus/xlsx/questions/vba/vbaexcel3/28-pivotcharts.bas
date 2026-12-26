' Charts of pivot tables on sheets: what they show, what becomes one, what they refuse, how they follow their table, their looks and their buttons.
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

Private Function New_(wb As Workbook, p As PivotTable, k As Long) As Chart
    Dim s As Shape
    Set s = wb.Worksheets(1).Shapes.AddChart2(201, k, 500, 10, 300, 200): s.Chart.SetSourceData p.TableRange1: E "source"
    Set New_ = s.Chart
End Function

Private Sub Ser(c As Chart, what As String)
    Dim s, v, l
    said = said & "-- " & what & ": type " & c.ChartType & ", " & c.HasPivotFields & ", " & c.SeriesCollection.Count & " title " & c.HasTitle & " legend " & c.HasLegend & vbLf: E "c"
    For Each s In c.SeriesCollection
        said = said & " " & s.Name & " | " & s.Formula & vbLf: E " f"
        l = "": For Each v In s.XValues: l = l & v & ",": Next: E " xv": said = said & "   " & l & vbLf
        l = "": For Each v In s.Values: l = l & v & ",": Next: E " v": said = said & "   " & l & vbLf
    Next
End Sub

Private Sub Looks(c As Chart, what As String)
    Dim s
    said = said & "-- " & what & vbLf
    For Each s In c.SeriesCollection
        said = said & " " & s.Name & " " & Tint(s.Format.Fill.ForeColor.RGB) & " labels " & s.HasDataLabels & " point " & Tint(s.Points(2).Format.Fill.ForeColor.RGB) & vbLf: E " s"
    Next
End Sub

Private Sub Vals(c As Chart, what As String)
    Dim s, v, l
    said = said & "-- " & what & ": " & c.ChartType & ", " & c.SeriesCollection.Count & vbLf
    For Each s In c.SeriesCollection
        l = s.Name & " |": For Each v In s.XValues: l = l & " " & v: Next: E " xv"
        l = l & " |": For Each v In s.Values: l = l & " " & v: Next: E " v"
        said = said & " " & l & vbLf
    Next
End Sub

Private Function Tint(c As Long) As String
    Tint = IIf(c = 255, "red", IIf(c = 65280, "green", "own"))
End Function

Public Function OneField() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Dim c As Chart, k
    Set p = Made(wb, False): Set c = New_(wb, p, 51): Ser c, "one data field"
    p.PivotFields("Region").PivotItems("North").ShowDetail = False: Ser c, "collapsed"
    p.PivotFields("Region").PivotItems("North").ShowDetail = True: p.RowAxisLayout 1: Ser c, "tabular"
    p.PivotFields("City").AutoSort 2, "Sum S": Ser c, "sorted"
    p.PivotFields("Year").PivotItems("2020").Visible = False: Ser c, "filtered": p.PivotFields("Year").PivotItems("2020").Visible = True
    p.PivotFields("Year").Orientation = 1: Ser c, "year to rows": p.PivotFields("Year").Orientation = 2
    p.PivotFields("Year").Orientation = 0: Ser c, "no columns"
    p.PivotFields("City").Orientation = 0: Ser c, "region alone"
    p.PivotFields("Region").Orientation = 0: Ser c, "nothing but data"
    p.PivotFields("Region").Orientation = 2: Ser c, "region across"
    wb.Close False
    OneField = Told()
End Function

Public Function TwoFields() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Dim c As Chart, k
    Set p = Made(wb): Set c = New_(wb, p, 51): Ser c, "two data fields"
    p.DataPivotField.Orientation = 1: Ser c, "values on rows"
    p.DataPivotField.Orientation = 2: p.DataPivotField.Position = 1: Ser c, "values outside"
    p.PivotFields("Region").Orientation = 2: Ser c, "region across"
    p.PivotFields("Region").Orientation = 3: Ser c, "region a filter": p.PivotFields("Region").CurrentPage = "North": Ser c, "north"
    p.PivotFields("Max C").Orientation = 0: Ser c, "one data field"
    p.PivotFields("Sum S").Orientation = 0: Ser c, "none"
    p.AddDataField p.PivotFields("Cost"), "New", -4157: Ser c, "another"
    p.ClearTable: Ser c, "empty"
    wb.Close False
    TwoFields = Told()
End Function

Public Function Kinds() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Dim c As Chart, k
    For Each k In Array(51, 4, 5, -4120, -4151, 1, 57, 52, 65, 54, 60, 83)
        Set p = Made(wb, False): Set c = New_(wb, p, CLng(k)): Ser c, "kind " & k: p.TableRange2.Clear: E "clear": W c.HasPivotFields, c.SeriesCollection.Count: E "after clear"
    Next
    wb.Close False
    Kinds = Told()
End Function

Public Function KeptLooks() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Dim c As Chart, k
    Set p = Made(wb, False): Set c = New_(wb, p, 51)
    c.SeriesCollection(1).Format.Fill.ForeColor.RGB = 255: c.SeriesCollection(2).HasDataLabels = True: c.SeriesCollection(1).Points(2).Format.Fill.ForeColor.RGB = 65280: E "looks"
    p.PivotFields("City").Orientation = 0: Looks c, "city off": p.PivotFields("City").Orientation = 1: p.PivotFields("City").Position = 2: Looks c, "city back"
    p.PivotFields("Year").Orientation = 0: Looks c, "year off": p.PivotFields("Year").Orientation = 2: Looks c, "year back"
    p.PivotFields("Year").AutoSort 2, "Year": Looks c, "year turned"
    c.SeriesCollection(1).Delete: E "delete": Ser c, "deleted"
    c.SeriesCollection.NewSeries: E "new": c.SeriesCollection(1).Values = "=Sheet1!A1:A3": E "values": c.SeriesCollection(1).Name = "x": E "name": c.PlotBy = 1: E "plotby": Ser c, "plotby"
    c.SetSourceData wb.Worksheets(1).Range("A1:B5"): E "source"
    p.TableRange2.Clear: E "clear": Ser c, "gone": W c.HasPivotFields, TypeName(c.PivotLayout): E "after"
    c.SetSourceData wb.Worksheets(1).Range("A1:B5"): E "source"
    Set c = wb.Worksheets(1).ChartObjects(1).Chart: E "c": W wb.Worksheets(1).ChartObjects.Count
    wb.Close False
    KeptLooks = Told()
End Function

Public Function Moved() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Dim c As Chart, s As Shape, q As PivotTable, x As PivotCache
    Set p = Made(wb, False): Set c = New_(wb, p, 51)
    Set q = p.PivotCache.CreatePivotTable(wb.Worksheets(1).Range("H30"), "P2"): E "second": Ser c, "still"
    p.Location = "Tabelle1!K5": E "loc": Vals c, "moved"
    p.Name = "Other": Vals c, "renamed": W c.PivotLayout.PivotTable.Name: E "n"
    wb.Worksheets(1).Rows(1).Insert: Vals c, "row in"
    wb.Worksheets(1).Name = "Data x": Vals c, "sheet renamed"
    wb.Worksheets(1).Copy , wb.Worksheets(1): E "copy": Set c = wb.Worksheets(2).ChartObjects(1).Chart: Vals c, "copied sheet": W c.PivotLayout.PivotTable.Parent.Name, c.PivotLayout.PivotTable.Name: E "n"
    Set x = wb.PivotCaches.Create(1, wb.Worksheets(1).Range("A2:E14")): Set s = x.CreatePivotChart(wb.Worksheets(1), 51, 10, 300, 200, 100): E "cpc": W TypeName(s): W s.Chart.PivotLayout.PivotTable.Name, s.Chart.PivotLayout.PivotTable.Parent.Name: E "names"
    wb.Close False
    Moved = Told()
End Function

Public Function Collapsed() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Dim c As Chart, k
    Set p = Made(wb, False): Set c = New_(wb, p, 51)
    p.PivotFields("Region").PivotItems("North").ShowDetail = False
    p.PivotFields("Region").PivotItems("North").ShowDetail = True: p.PivotFields("Sum S").NumberFormat = "0.00"
    p.PivotFields("Year").Orientation = 0
    p.PivotFields("City").Orientation = 0
    p.PivotFields("Region").Orientation = 0
    p.PivotFields("Region").Orientation = 2
    p.PivotFields("City").Orientation = 2
    p.TableRange2.Clear
    wb.Close False
    Collapsed = Told()
End Function

Public Function Blanks() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Dim c As Chart, k
    Set p = Made(wb): Set c = New_(wb, p, 51)
    p.DataPivotField.Orientation = 1
    p.ColumnGrand = False: p.RowGrand = False: p.PivotFields("Region").LayoutBlankLine = True: Ser c, "blank"
    p.PivotFields("Max C").Orientation = 0: p.PivotFields("City").ShowAllItems = True: Ser c, "all"
    p.NullString = "-": Ser c, "null text": p.DisplayNullString = False: Ser c, "no null"
    p.PivotCache.CalculatedMembers.Count: Err.Clear
    c.HasTitle = False: Ser c, "no title": p.PivotFields("Year").Orientation = 0: Ser c, "one"
    wb.Close False
    Blanks = Told()
End Function

Public Function Touched() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Dim c As Chart, s As Shape, r, sh
    Set p = Made(wb, False): Set sh = wb.Worksheets(1)
    For Each r In Array("A1:J9", "F1:M20", "H2", "H3", "G3:H3", "L5", "H12:H13", "A1:B5,I5:I6")
        Set s = sh.Shapes.AddChart2(201, 51, 500, 10, 300, 200): s.Chart.SetSourceData sh.Range(r): E "src": W r, s.Chart.HasPivotFields, s.Chart.SeriesCollection.Count: E "x": s.Delete
    Next
    Set c = New_(wb, p, 51): c.ChartType = -4169: E "to xy": W c.ChartType: c.ChartType = 5: E "to pie": W c.ChartType, c.SeriesCollection.Count: c.ChartType = 88: E "to stock": W c.ChartType: c.ChartType = 118: E "to 118": W c.ChartType
    c.ChartType = 51: c.SeriesCollection(2).ChartType = 4: E "series line": W c.SeriesCollection(1).ChartType, c.SeriesCollection(2).ChartType: c.SeriesCollection(2).AxisGroup = 2: E "second": W c.SeriesCollection(2).AxisGroup
    p.PivotFields("City").Orientation = 0: W c.SeriesCollection(1).ChartType, c.SeriesCollection(2).ChartType, c.SeriesCollection(2).AxisGroup: E "kept"
    p.PivotFields("Year").Orientation = 0: W c.SeriesCollection(1).ChartType, c.SeriesCollection.Count: E "one": p.PivotFields("Year").Orientation = 2: W c.SeriesCollection(1).ChartType, c.SeriesCollection(2).ChartType, c.SeriesCollection(2).AxisGroup: E "back"
    c.SeriesCollection(1).Name = "Mine": E "name": W c.SeriesCollection(1).Name, c.SeriesCollection(1).Formula: c.SeriesCollection(1).XValues = "=Tabelle1!A1:A3": E "xv": c.SeriesCollection(1).PlotOrder = 2: E "po": W c.SeriesCollection(1).Name: c.SeriesCollection(1).Formula = "=SERIES(,,Tabelle1!A1:A3,1)": E "formula"
    c.SeriesCollection.Add sh.Range("D1:D5"): E "add": c.SeriesCollection.Extend sh.Range("D1:D5"): E "extend": c.HasDataTable = True: E "dt": c.ChartWizard sh.Range("A1:B5"): E "wizard"
    c.SeriesCollection(1).Delete: E "del": W c.SeriesCollection.Count: p.PivotCache.Refresh: W "refreshed", c.SeriesCollection.Count: p.Update: W "updated", c.SeriesCollection.Count: p.PivotFields("City").Orientation = 1: W "changed", c.SeriesCollection.Count
    sh.Range("D2").Value = 100: p.PivotCache.Refresh: Ser c, "new values"
    wb.Close False
    Touched = Told()
End Function

Public Function KindsKept() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Dim c As Chart, i
    Set p = Made(wb, False): Set c = New_(wb, p, 51)
    c.SeriesCollection(1).ChartType = 4: W c.SeriesCollection(1).ChartType, c.SeriesCollection(2).ChartType: E "x"
    p.PivotFields("Region").Orientation = 2: p.PivotFields("Year").Orientation = 1: For i = 1 To c.SeriesCollection.Count: W c.SeriesCollection(i).Name, c.SeriesCollection(i).ChartType, c.SeriesCollection(i).AxisGroup: Next: E "swap"
    p.PivotFields("Region").Orientation = 1: p.PivotFields("Year").Orientation = 2: For i = 1 To c.SeriesCollection.Count: W c.SeriesCollection(i).Name, c.SeriesCollection(i).ChartType, c.SeriesCollection(i).AxisGroup: Next: E "back"
    c.SeriesCollection(1).AxisGroup = 2: W c.SeriesCollection(1).ChartType, c.SeriesCollection(1).AxisGroup, c.SeriesCollection(2).ChartType, c.SeriesCollection(2).AxisGroup: E "second"
    p.PivotFields("Region").Orientation = 2: p.PivotFields("Year").Orientation = 1: For i = 1 To c.SeriesCollection.Count: W c.SeriesCollection(i).Name, c.SeriesCollection(i).ChartType, c.SeriesCollection(i).AxisGroup: Next: E "swap"
    c.ChartType = 51: p.PivotFields("City").Orientation = 2: p.PivotFields("Region").Orientation = 0: For i = 1 To c.SeriesCollection.Count: W c.SeriesCollection(i).Name, c.SeriesCollection(i).ChartType, c.SeriesCollection(i).AxisGroup: Next: E "four"
    c.SeriesCollection(3).ChartType = 4: c.SeriesCollection(2).ChartType = 1: p.PivotFields("City").PivotItems("Aix").Visible = False: For i = 1 To c.SeriesCollection.Count: W c.SeriesCollection(i).Name, c.SeriesCollection(i).ChartType, c.SeriesCollection(i).AxisGroup: Next: E "first gone"
    p.PivotFields("City").PivotItems("Aix").Visible = True: For i = 1 To c.SeriesCollection.Count: W c.SeriesCollection(i).Name, c.SeriesCollection(i).ChartType, c.SeriesCollection(i).AxisGroup: Next: E "first back"
    wb.Close False
    KindsKept = Told()
End Function

Public Function Buttons() As String
    Dim wb As Workbook, p As PivotTable, v
    On Error Resume Next
    Set wb = Workbooks.Add
    Dim c As Chart, s As Shape, q, x
    Set p = Made(wb, False): Set c = New_(wb, p, 51): c.Parent.Name = "Mine"
    c.PlotBy = 2: E "same": W p.PivotFields("Year").Orientation, c.PlotBy: c.PlotBy = 1: E "swap": W p.PivotFields("Year").Orientation, p.PivotFields("Region").Orientation, c.PlotBy, c.SeriesCollection.Count: E "x"
    c.ShowAllFieldButtons = False: W c.ShowAllFieldButtons, c.ShowAxisFieldButtons, c.ShowLegendFieldButtons, c.ShowValueFieldButtons, c.ShowReportFilterFieldButtons, c.ShowExpandCollapseEntireFieldButtons: E "btn": c.ShowAxisFieldButtons = True: W c.ShowAllFieldButtons: c.ShowExpandCollapseEntireFieldButtons = False: W c.ShowExpandCollapseEntireFieldButtons
    Set x = c.Location(1): E "loc": W TypeName(x), x.HasPivotFields, x.PivotLayout.PivotTable.Name, x.SeriesCollection.Count: E "sheet"
    Set x = x.Location(2, wb.Worksheets(1).Name): E "loc back": W TypeName(x), x.HasPivotFields: E "back"
    Set s = wb.Worksheets(1).ChartObjects(1).Duplicate.ShapeRange(1): E "dup": W s.Chart.HasPivotFields, s.Chart.PivotLayout.PivotTable.Name: E "dup"
    Set q = p.PivotCache.CreatePivotTable(wb.Worksheets(1).Range("H30"), "P2"): s.Chart.SetSourceData q.TableRange1: E "other table": W s.Chart.PivotLayout.PivotTable.Name, s.Chart.SeriesCollection.Count: E "o"
    wb.Worksheets(1).Range("H31").Select: Set s = wb.Worksheets(1).Shapes.AddChart2(201, 51): W s.Chart.HasPivotFields, s.Chart.SeriesCollection.Count, s.Chart.PivotLayout.PivotTable.Name: E "empty table": s.Name = "Emp"
    Set x = wb.Charts.Add2: W TypeName(x), x.HasPivotFields: E "add2"
    wb.Close False
    Buttons = Told()
End Function
