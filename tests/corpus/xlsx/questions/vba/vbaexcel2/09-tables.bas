' Tables: ListObjects and what a table has: ranges, rows, columns, totals, styles, filters.
'== Questions
Option Explicit

Private Sub Sales(ws As Worksheet, Optional address As String = "B2")
    With ws.Range(address)
        .Resize(1, 3).Value = Array("Item", "Count", "Price")
        .Offset(1).Resize(1, 3).Value = Array("pen", 3, 1.5)
        .Offset(2).Resize(1, 3).Value = Array("ink", 1, 4)
        .Offset(3).Resize(1, 3).Value = Array("pad", 2, 2.25)
    End With
End Sub

Public Function Making() As String
    Dim ws As Worksheet, lo As ListObject
    On Error Resume Next
    Set ws = Fresh
    Sales ws
    P ws.ListObjects.Count: Er: P ws.Range("B2").ListObject Is Nothing: Er: P ws.ListObjects(1): Er: P ws.ListObjects("x"): Er
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("B2:D5"), , xlYes)
    P lo.Name: Er: P lo.DisplayName: Er: P lo.Range.Address: Er: P lo.HeaderRowRange.Address: Er: P lo.DataBodyRange.Address: Er: P lo.TotalsRowRange: Er: P lo.InsertRowRange: Er
    P lo.TableStyle: Er: P TypeName(lo.TableStyle): Er: P lo.ShowHeaders: Er: P lo.ShowTotals: Er: P lo.ShowAutoFilter: Er: P lo.ShowAutoFilterDropDown: Er: P lo.SourceType: Er: P lo.Active: Er
    P lo.ShowTableStyleRowStripes: Er: P lo.ShowTableStyleColumnStripes: Er: P lo.ShowTableStyleFirstColumn: Er: P lo.ShowTableStyleLastColumn: Er
    P lo.Comment: Er: P lo.AlternativeText: Er: P lo.Summary: Er: P lo.DisplayRightToLeft: Er: P lo.QueryTable: Er: P lo.XmlMap: Er: P lo.SharePointURL: Er
    P ws.Range("C3").ListObject.Name: Er: P ws.Range("A1:C3").ListObject: Er: P ws.Range("B2:C3").ListObject.Name: Er: P ws.Range("E5").ListObject Is Nothing: Er
    P ws.ListObjects(1).Name: Er: P ws.ListObjects(lo.Name).Range.Address: Er: P ws.ListObjects.Count: Er
    P lo: Er
    lo.Name = "Sales": Note: P lo.Name: Er: P lo.DisplayName: Er: P ws.ListObjects("SALES").Name: Er: P ws.Range("Sales").Address: Er: P ws.Range("Sales[#All]").Address: Er: P ws.Range("Sales[Count]").Address: Er
    P ws.Range("Sales[[#Headers],[Price]]").Address: Er: P [Sales[Price]].Address: Er: P Range("Sales[[Item]:[Count]]").Address: Er
    lo.Name = "has blank": Note: P lo.Name: Er
    lo.Name = "A1": Note: P lo.Name: Er
    lo.DisplayName = "Items": Note: P lo.Name: Er: P lo.DisplayName: Er
    P ws.ListObjects.Add(xlSrcRange, ws.Range("C3:F9"), , xlYes): Er
    P ws.ListObjects.Add(xlSrcRange, ws.Range("H2:I4"), , xlNo).Range.Address: Er: P Held(ws.Range("H2:I6")): Er
    P ws.ListObjects(2).Name: Er
    ws.ListObjects(2).Name = "Items": Note
    ws.Range("K1").Value = "a": ws.Range("L1").Value = "a": ws.Range("K2").Value = 5: ws.Range("M1").Value = 7
    P ws.ListObjects.Add(xlSrcRange, ws.Range("K1").CurrentRegion, , xlYes).Range.Address: Er: P Held(ws.Range("K1:M2")): Er
    ws.Range("O1:P1").Value = Array("x", "y"): ws.Range("O2:P2").Value = Array(1, 2)
    ws.Range("O1").Select
    Set lo = ws.ListObjects.Add: Note: P lo.Range.Address: Er: P lo.HeaderRowRange.Address: Er
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("R1:S1"), , xlYes): Note: P lo.Range.Address: Er: P lo.DataBodyRange: Er: P lo.InsertRowRange.Address: Er: P lo.ListRows.Count: Er
    P ws.ListObjects.Count: Er
    Making = Done()
End Function

Public Function Rows() As String
    Dim ws As Worksheet, lo As ListObject, lr As ListRow
    On Error Resume Next
    Set ws = Fresh
    Sales ws
    ws.Range("B7").Value = "below"
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("B2:D5"), , xlYes): lo.Name = "Sales"
    P lo.ListRows.Count: Er: P lo.ListRows(1).Range.Address: Er: P lo.ListRows(3).Index: Er: P lo.ListRows(4): Er: P lo.ListRows(0): Er
    Set lr = lo.ListRows.Add: Note: P lr.Index: Er: P lr.Range.Address: Er: P lo.Range.Address: Er: P ws.Range("B7").Value: Er: P ws.Range("B8").Value: Er
    lr.Range(1, 1).Value = "cap": lr.Range.Cells(1, 2).Value = 9: P Held(lo.DataBodyRange): Er
    Set lr = lo.ListRows.Add(2): Note: P lr.Index: Er: P lr.Range.Address: Er: P Held(lo.DataBodyRange): Er: P Held(ws.Range("B8:B10")): Er
    lr.Range.Value = Array("map", 4, 5): P Held(lo.DataBodyRange): Er
    lr.Delete: Note: P Held(lo.DataBodyRange): Er: P lr.Index: Er: P Held(ws.Range("B7:B10")): Er
    lo.ListRows(1).Delete: Note: P lo.ListRows.Count: Er: P lo.Range.Address: Er
    P lo.ListRows.Add(9): Er: P lo.ListRows.Add(0): Er: P lo.ListRows.Add(4).Index: Er
    P lo.ListRows.Add(, False).Index: Er: P lo.Range.Address: Er
    lo.DataBodyRange.Delete: Note: P lo.ListRows.Count: Er: P lo.DataBodyRange Is Nothing: Er: P lo.Range.Address: Er: P lo.InsertRowRange.Address: Er
    Set lr = lo.ListRows.Add: Note: P lr.Range.Address: Er: P lo.Range.Address: Er: P lo.DataBodyRange.Address: Er
    lr.Range.Cells(1, 1).Value = "one": P lo.ListRows.Count: Er: P Held(lo.Range): Er
    lo.ListRows(1).Delete: Note: P lo.ListRows.Count: Er: P Held(lo.Range): Er
    ws.Range("B3").Value = "typed": P lo.ListRows.Count: Er: P lo.DataBodyRange.Address: Er
    lo.Resize ws.Range("B2:D8"): Note: P lo.Range.Address: Er: P lo.ListRows.Count: Er
    lo.Resize ws.Range("B2:E4"): Note: P lo.Range.Address: Er: P Held(lo.HeaderRowRange): Er
    lo.Resize ws.Range("B3:E5"): Note: P lo.Range.Address: Er
    lo.Resize ws.Range("B2:E2"): Note: P lo.Range.Address: Er
    lo.Resize ws.Range("G2:I4"): Note: P lo.Range.Address: Er
    Rows = Done()
End Function

Public Function Columns() As String
    Dim ws As Worksheet, lo As ListObject, lc As ListColumn
    On Error Resume Next
    Set ws = Fresh
    Sales ws
    ws.Range("F2").Value = "beside"
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("B2:D5"), , xlYes): lo.Name = "Sales"
    P lo.ListColumns.Count: Er: P lo.ListColumns(2).Name: Er: P lo.ListColumns("Price").Index: Er: P lo.ListColumns("price").Range.Address: Er: P lo.ListColumns(1).DataBodyRange.Address: Er: P lo.ListColumns("none"): Er: P lo.ListColumns(9): Er
    P lo.ListColumns(1): Er: P lo.ListColumns(1).Total: Er
    Set lc = lo.ListColumns.Add: Note: P lc.Name: Er: P lc.Index: Er: P lc.Range.Address: Er: P lo.Range.Address: Er: P Held(ws.Range("E2:H2")): Er
    lc.Name = "Sum": Note: P ws.Range("E2").Value: Er
    lc.DataBodyRange.Formula = "=[@Count]*[@Price]": Note: P Held(lc.DataBodyRange): Er: P Held(ws.Range("E3:E3")): Er: P ws.Range("E4").Value: Er
    ws.Range("E3").Formula = "=Sales[@Count]*2": Note: P Held(lc.DataBodyRange): Er
    Set lc = lo.ListColumns.Add(2): Note: P lc.Name: Er: P lc.Range.Address: Er: P Held(lo.HeaderRowRange): Er
    lc.DataBodyRange.Value = 1: P Held(lo.ListColumns(2).DataBodyRange): Er
    lc.Delete: Note: P Held(lo.HeaderRowRange): Er: P lo.Range.Address: Er: P lc.Index: Er
    lo.ListColumns("Price").Name = "Item": Note: P Held(lo.HeaderRowRange): Er
    lo.ListColumns(3).Name = "": Note: P Held(lo.HeaderRowRange): Er
    ws.Range("C2").Value = 5: P lo.ListColumns(2).Name: Er: P ws.Range("C2").Value: Er
    ws.Range("C2").Value = "Item": P lo.ListColumns(2).Name: Er: P ws.Range("C2").Value: Er
    ws.Range("C2").ClearContents: P lo.ListColumns(2).Name: Er: P ws.Range("C2").Value: Er
    ws.Range("F2").Value = "Next": P lo.Range.Address: Er
    ws.Range("F3").Value = 5: P lo.Range.Address: Er
    ws.Range("B6").Value = "more": P lo.Range.Address: Er: P Held(ws.Range("E6:E6")): Er
    P lo.ListColumns(1).ListDataFormat.Type: Er
    Columns = Done()
End Function

Public Function Totals() As String
    Dim ws As Worksheet, lo As ListObject, i As Long
    On Error Resume Next
    Set ws = Fresh
    Sales ws
    ws.Range("B6").Value = "below"
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("B2:D5"), , xlYes): lo.Name = "Sales"
    lo.ShowTotals = True: Note: P lo.Range.Address: Er: P lo.TotalsRowRange.Address: Er: P Held(lo.TotalsRowRange): Er: P lo.DataBodyRange.Address: Er: P Held(ws.Range("B6:B8")): Er
    P lo.ListColumns(3).TotalsCalculation: Er: P lo.ListColumns(1).TotalsCalculation: Er
    For i = 0 To 9
        lo.ListColumns(2).TotalsCalculation = i: Note: P Held(lo.ListColumns(2).Total): Er: P lo.ListColumns(2).TotalsCalculation: Er
    Next
    lo.ListColumns(2).Total.Formula = "=MAX(Sales[Count])+1": Note: P lo.ListColumns(2).TotalsCalculation: Er: P lo.ListColumns(2).Total.Value: Er
    P lo.ListColumns(1).Total.Value: Er: P lo.ListColumns(1).Total.Address: Er
    lo.ListColumns(1).Total.Value = "All": P Held(lo.TotalsRowRange): Er
    P lo.ListRows.Add.Range.Address: Er: P lo.TotalsRowRange.Address: Er
    lo.ShowTotals = False: Note: P lo.Range.Address: Er: P Held(ws.Range("B6:D9")): Er
    lo.ShowTotals = True: Note: P Held(lo.TotalsRowRange): Er
    lo.ShowHeaders = False: Note: P lo.Range.Address: Er: P lo.HeaderRowRange: Er: P Held(ws.Range("B2:D3")): Er: P lo.ShowAutoFilter: Er
    lo.ShowHeaders = True: Note: P lo.Range.Address: Er: P lo.HeaderRowRange.Address: Er: P Held(ws.Range("B2:D3")): Er
    Totals = Done()
End Function

Public Function Looks() As String
    Dim ws As Worksheet, lo As ListObject, v As Variant
    On Error Resume Next
    Set ws = Fresh
    Sales ws
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("B2:D5"), , xlYes, , "TableStyleLight9"): lo.Name = "Sales"
    P lo.TableStyle: Er: P lo.TableStyle.Name: Er: P lo.TableStyle.NameLocal: Er: P lo.TableStyle.BuiltIn: Er
    lo.TableStyle = "TableStyleMedium4": Note: P lo.TableStyle.Name: Er
    lo.TableStyle = "nothing like it": Note: P lo.TableStyle.Name: Er
    lo.TableStyle = "": Note: P lo.TableStyle: Er
    lo.TableStyle = "TableStyleMedium2"
    lo.ShowTableStyleColumnStripes = True: lo.ShowTableStyleRowStripes = False: lo.ShowTableStyleFirstColumn = True: lo.ShowTableStyleLastColumn = True: Note
    P lo.ShowTableStyleRowStripes: Er: P lo.ShowTableStyleColumnStripes: Er: P lo.ShowTableStyleFirstColumn: Er: P lo.ShowTableStyleLastColumn: Er
    P ws.Range("B2").Interior.Color: Er: P ws.Range("B2").DisplayFormat.Interior.Color: Er: P ws.Range("B2").DisplayFormat.Font.Color: Er: P ws.Range("B2").DisplayFormat.Font.Bold: Er: P ws.Range("B3").DisplayFormat.Interior.Color: Er: P ws.Range("C3").DisplayFormat.Interior.Color: Er
    lo.Comment = "what": Note: P lo.Comment: Er: lo.AlternativeText = "alt": Note: P lo.AlternativeText: Er: lo.Summary = "sum": Note: P lo.Summary: Er
    lo.ShowAutoFilter = False: Note: P lo.ShowAutoFilter: Er: P lo.AutoFilter Is Nothing: Er
    lo.ShowAutoFilter = True: Note: P lo.AutoFilter.Range.Address: Er: P lo.AutoFilter.FilterMode: Er
    lo.Range.AutoFilter Field:=1, Criteria1:="pen": Note: P lo.AutoFilter.Filters(1).Criteria1: Er: P lo.Range.SpecialCells(xlCellTypeVisible).Address: Er: P ws.AutoFilterMode: Er: P ws.FilterMode: Er: P ws.AutoFilter Is Nothing: Er
    lo.AutoFilter.ShowAllData: Note: P lo.AutoFilter.FilterMode: Er
    lo.ShowAutoFilterDropDown = False: Note: P lo.ShowAutoFilterDropDown: Er: P lo.ShowAutoFilter: Er
    lo.DataBodyRange.AutoFilter 2, ">1": Note: P lo.Range.SpecialCells(xlCellTypeVisible).Address: Er
    lo.AutoFilter.ShowAllData
    lo.Unlist: Note: P ws.ListObjects.Count: Er: P Held(ws.Range("B2:D3")): Er: P ws.Range("B2").Interior.Color: Er: P lo.Name: Er
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("B2:D5"), , xlYes)
    lo.Delete: Note: P ws.ListObjects.Count: Er: P Held(ws.Range("B2:D5")): Er
    Looks = Done()
End Function

Public Function Styles() As String
    Dim ws As Worksheet, s As TableStyle, lo As ListObject
    On Error Resume Next
    Set ws = Fresh
    P ActiveWorkbook.TableStyles.Count: Er: P ActiveWorkbook.TableStyles(1).Name: Er: P ActiveWorkbook.TableStyles("TableStyleMedium2").BuiltIn: Er: P ActiveWorkbook.DefaultTableStyle: Er: P ActiveWorkbook.DefaultPivotTableStyle: Er
    P ActiveWorkbook.TableStyles("none"): Er
    Set s = ActiveWorkbook.TableStyles.Add("Mine"): Note: P s.Name: Er: P s.BuiltIn: Er: P s.ShowAsAvailableTableStyle: Er: P s.ShowAsAvailablePivotTableStyle: Er: P s.TableStyleElements.Count: Er
    P s.TableStyleElements(xlHeaderRow).HasFormat: Er
    s.TableStyleElements(xlHeaderRow).Font.Bold = True: Note: s.TableStyleElements(xlHeaderRow).Interior.Color = RGB(10, 20, 30): Note: P s.TableStyleElements(xlHeaderRow).HasFormat: Er: P s.TableStyleElements(xlHeaderRow).Interior.Color: Er: P s.TableStyleElements(xlHeaderRow).Font.Bold: Er
    P s.TableStyleElements(xlRowStripe1).StripeSize: Er: s.TableStyleElements(xlRowStripe1).StripeSize = 2: Note: P s.TableStyleElements(xlRowStripe1).StripeSize: Er
    s.TableStyleElements(xlWholeTable).Borders(xlEdgeBottom).LineStyle = xlContinuous: Note: P s.TableStyleElements(xlWholeTable).Borders(xlEdgeBottom).LineStyle: Er
    Sales ws
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("B2:D5"), , xlYes): lo.TableStyle = "Mine": Note: P lo.TableStyle.Name: Er: P ws.Range("B2").DisplayFormat.Interior.Color: Er: P ws.Range("B2").DisplayFormat.Font.Bold: Er
    P s.Duplicate("Second").Name: Er: P s.Duplicate.Name: Er: P ActiveWorkbook.TableStyles.Count: Er
    s.TableStyleElements(xlHeaderRow).Clear: Note: P s.TableStyleElements(xlHeaderRow).HasFormat: Er
    s.Delete: Note: P lo.TableStyle: Er
    ActiveWorkbook.TableStyles("TableStyleMedium2").Delete: Note
    ActiveWorkbook.TableStyles("Second").Delete
    P ActiveWorkbook.TableStyles.Count: Er
    P ActiveWorkbook.TableStyles.Add("TableStyleMedium2"): Er
    ActiveWorkbook.DefaultTableStyle = "TableStyleLight1": Note: P ActiveWorkbook.DefaultTableStyle: Er: ActiveWorkbook.DefaultTableStyle = "TableStyleMedium2"
    Styles = Done()
End Function

' Programs as people write them for tables.
Public Function Programs() As String
    Dim ws As Worksheet, lo As ListObject, r As ListRow, c As ListColumn, d As Object, x As Variant, f As Range
    On Error Resume Next
    Set ws = Fresh
    Sales ws, "A1"
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1").CurrentRegion, , xlYes)
    lo.Name = "tblSales"
    With lo.ListRows.Add
        .Range(1) = "nib": .Range(2) = 12: .Range(3) = 0.5
    End With
    For Each r In lo.ListRows
        If r.Range.Cells(1, lo.ListColumns("Count").Index).Value > 2 Then r.Range.Interior.Color = vbGreen
    Next
    P ws.Range("A2").Interior.Color: Er: P ws.Range("A3").Interior.Color: Er: P ws.Range("A5").Interior.Color: Er
    For Each c In lo.ListColumns
        P c.Name & c.Index: Er
    Next
    P Application.WorksheetFunction.Sum(lo.ListColumns("Count").DataBodyRange): Er
    P Application.Sum(Range("tblSales[Count]")): Er
    P Evaluate("SUMPRODUCT(tblSales[Count],tblSales[Price])"): Er
    Set f = lo.ListColumns("Item").DataBodyRange.Find("ink", LookAt:=xlWhole)
    P f.Address: Er: P lo.ListRows(f.Row - lo.HeaderRowRange.Row).Range.Cells(1, 3).Value: Er
    x = lo.DataBodyRange.Value: P UBound(x, 1) & "x" & UBound(x, 2): Er
    P Application.Match("pad", lo.ListColumns(1).DataBodyRange, 0): Er
    P Intersect(ws.Rows(3), lo.ListColumns("Price").Range).Value: Er
    lo.ListColumns("Price").DataBodyRange.NumberFormat = "0.00": P lo.ListColumns(3).DataBodyRange.Cells(1).Text: Er
    lo.Range.Copy ws.Range("H1"): P ws.ListObjects.Count: Er
    ws.Range("A1").Select: Range(Selection, Selection.End(xlDown)).Select: P Selection.Address: Er
    lo.DataBodyRange.Rows(2).Select: P Selection.Address: Er: Selection.Delete: P lo.Range.Address: Er
    lo.HeaderRowRange.Cells(1, 2).Value = "Number": P lo.ListColumns(2).Name: Er
    P ActiveCell.ListObject.Name: Er
    Do While lo.ListRows.Count > 0
        lo.ListRows(1).Delete
    Loop
    P lo.Range.Address: Er
    P ActiveSheet.ListObjects("tblSales").ListColumns.Count: Er
    Programs = Done()
End Function
